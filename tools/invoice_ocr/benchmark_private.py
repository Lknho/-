"""Benchmark the real invoice pipeline on a private, user-provided folder.

The source folder is read-only. Rendered pages, extracted archives and reports are
written below datasets/invoice_ocr/local, which is ignored by Git. PDF text-layer
fields are used as reference values; image-only invoices can be added through a
private annotations JSON file.
"""
from __future__ import annotations

import argparse
import ast
import hashlib
import json
import math
import os
import re
import statistics
import sys
import tempfile
import time
import zipfile
from datetime import datetime
from functools import lru_cache
from pathlib import Path

import numpy as np
from PIL import Image

from evaluate import ROOT, field_equal, make_engine, normalize_date, normalize_text
from evaluate_crop import load_splitter

sys.path.insert(0, str(ROOT))
from invoice_crop import split_with_ocr_guard

IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff"}


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def safe_extract(archive: Path, destination: Path) -> list[Path]:
    """Extract a ZIP without allowing paths outside destination."""
    destination.mkdir(parents=True, exist_ok=True)
    extracted = []
    with zipfile.ZipFile(archive) as handle:
        for info in handle.infolist():
            target = (destination / info.filename).resolve()
            if destination.resolve() not in target.parents and target != destination.resolve():
                raise ValueError(f"unsafe archive path: {info.filename}")
            if info.is_dir():
                target.mkdir(parents=True, exist_ok=True)
                continue
            target.parent.mkdir(parents=True, exist_ok=True)
            with handle.open(info) as source, target.open("wb") as output:
                output.write(source.read())
            extracted.append(target)
    return extracted


def build_inventory(source: Path, work_dir: Path, expand_archives: bool = True) -> list[dict]:
    files = sorted(path for path in source.rglob("*") if path.is_file())
    if expand_archives:
        expanded_dir = work_dir / "expanded"
        for index, archive in enumerate(sorted(source.rglob("*.zip"))):
            try:
                children = safe_extract(archive, expanded_dir / f"archive_{index:03d}")
                files.extend(children)
            except (OSError, ValueError, zipfile.BadZipFile):
                continue
    records = []
    seen: dict[str, str] = {}
    for path in sorted(set(files)):
        suffix = path.suffix.lower()
        if suffix not in IMAGE_SUFFIXES | {".pdf"}:
            continue
        try:
            digest = sha256_file(path)
        except OSError:
            continue
        relative = str(path)
        record = {
            "source": relative,
            "suffix": suffix,
            "sha256": digest,
            "duplicate_of": seen.get(digest),
        }
        seen.setdefault(digest, relative)
        records.append(record)
    return records


@lru_cache(maxsize=1)
def load_runtime_extractors():
    """Load the app's exact field extractors without importing the Tk GUI."""
    module_path = ROOT / "finance_app.py"
    tree = ast.parse(module_path.read_text(encoding="utf-8-sig"), filename=str(module_path))
    methods = {}
    for node in tree.body:
        if isinstance(node, ast.ClassDef):
            for child in node.body:
                if isinstance(child, ast.FunctionDef) and child.name in {
                    "_extract_invoice_fields", "_detect_document_type"
                }:
                    methods[child.name] = child
        elif isinstance(node, ast.FunctionDef) and node.name == "extract_invoice_number":
            methods[node.name] = node
    if not {"_extract_invoice_fields", "extract_invoice_number"}.issubset(methods):
        raise RuntimeError("runtime invoice extractors were not found")
    namespace = {"datetime": datetime, "re": re}
    exec(compile(ast.Module(body=list(methods.values()), type_ignores=[]), str(module_path), "exec"), namespace)

    class Dummy:
        pass

    dummy = Dummy()
    dummy._extract_invoice_fields = namespace["_extract_invoice_fields"].__get__(dummy)
    return namespace["extract_invoice_number"], dummy._extract_invoice_fields


def extract_runtime_fields(texts: list[str]) -> dict:
    invoice_number, extractor = load_runtime_extractors()
    fields = extractor(texts)
    return {
        "invoice_number": invoice_number(texts) or fields.get("invoice_number"),
        "date": fields.get("date"),
        "amount": fields.get("amount"),
    }


def normalize_result(result) -> list[str]:
    if result is None:
        return []
    if hasattr(result, "txts"):
        return [str(text) for text in result.txts]
    if isinstance(result, (tuple, list)) and len(result) == 2 and isinstance(result[0], (list, tuple)):
        return [str(line[1]) for line in result[0] if len(line) > 1]
    if isinstance(result, (list, tuple)):
        return [str(line[1]) for line in result if isinstance(line, (list, tuple)) and len(line) > 1]
    raise TypeError(f"unsupported OCR result: {type(result)!r}")


def ocr_array(engine, image: Image.Image) -> tuple[list[str], float]:
    array = np.array(image.convert("RGB"))
    started = time.perf_counter()
    texts = normalize_result(engine(array))
    return texts, time.perf_counter() - started


def open_pages(path: Path):
    import pymupdf
    document = pymupdf.open(path)
    try:
        for page_number, page in enumerate(document):
            pixmap = page.get_pixmap(matrix=pymupdf.Matrix(200 / 72, 200 / 72), alpha=False)
            image = Image.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples)
            yield page_number, image, page.get_text("text"), page.get_text("words")
    finally:
        document.close()


def reference_fields(text: str, words=None) -> dict:
    """Extract conservative reference values from a PDF text layer.

    PDF text order often places all labels before all values, so generic runtime
    regexes can jump from 价税合计 to an invoice number. Prefer explicit labels
    and reject implausibly long monetary values.
    """
    compact = re.sub(r"\s+", "", text)
    number = None
    if words:
        labels = [word for word in words if "发票号码" in word[4]]
        if labels:
            label = labels[0]
            label_y = (label[1] + label[3]) / 2
            candidates = []
            for word in words:
                value = re.fullmatch(r"\d{8}|\d{20}", word[4])
                word_y = (word[1] + word[3]) / 2
                if value and abs(word_y - label_y) <= 12 and word[0] >= label[0] - 5:
                    candidates.append((word[0], word[4]))
            if candidates:
                number = min(candidates)[1]
    if not number:
        match = re.search(r"发票号码[：:\s]*(\d{8,20})", text)
        if match:
            number = match.group(1)
    if not number and "发票号码" not in text:
        if words:
            positioned = [(word[1], word[0], word[4]) for word in words
                          if re.fullmatch(r"\d{8}|\d{20}", word[4])]
            if positioned:
                number = min(positioned)[2]
        if not number:
            candidates = re.findall(r"(?<!\d)(?:\d{20}|\d{8})(?!\d)", compact)
            long_ids = [value for value in candidates if len(value) == 20]
            number = (long_ids or candidates)[0] if candidates else None
    date_match = re.search(r"(20\d{2})年(\d{1,2})月(\d{1,2})日", compact)
    if not date_match:
        date_match = re.search(r"(20\d{2})[-/](\d{1,2})[-/](\d{1,2})", compact)
    date_value = (f"{date_match.group(1)}-{int(date_match.group(2)):02d}-{int(date_match.group(3)):02d}"
                  if date_match else None)
    amount = None
    if words:
        labels = [word for word in words if "小写" in word[4]]
        if labels:
            label = labels[0]
            label_y = (label[1] + label[3]) / 2
            candidates = []
            for word in words:
                value = re.search(r"[¥￥]?\s*(\d[\d,]*\.\d{1,2})", word[4])
                if not value:
                    continue
                word_y = (word[1] + word[3]) / 2
                if abs(word_y - label_y) <= 12 and word[0] >= label[0] - 5:
                    candidates.append((word[0], value.group(1).replace(",", "")))
            if candidates:
                amount = f"{float(min(candidates)[1]):.2f}"
    patterns = [
        r"[（(]小写[）)]\s*[¥￥]?\s*(\d[\d,]*\.?\d{0,2})",
        r"小写\s*[¥￥]?\s*(\d[\d,]*\.?\d{0,2})",
        r"价税合计[^\n]{0,40}?[¥￥]?\s*(\d[\d,]*\.?\d{0,2})",
        r"票价[:：\s]*[¥￥]?\s*(\d[\d,]*\.?\d{0,2})",
        r"金额[:：\s¥￥Y]*(\d[\d,]*\.?\d{0,2})\s*元",
    ]
    if "小写" in text:
        # PDF drawing order may put the amount far away from its label. In a
        # single-invoice document the first currency value after the label is
        # the total; never allow a long invoice ID to become the amount.
        patterns.insert(0, r"[¥￥]\s*(\d[\d,]*\.?\d{0,2})")
    for pattern in ([] if amount else patterns):
        for match in re.finditer(pattern, compact):
            candidate = match.group(1).replace(",", "")
            try:
                value = float(candidate)
            except ValueError:
                continue
            if 0 < value < 10_000_000 and len(candidate) <= 12:
                amount = f"{value:.2f}"
                break
        if amount:
            break
    return {"invoice_number": number, "date": date_value, "amount": amount}


def load_contour_detector():
    module_path = ROOT / "finance_app.py"
    tree = ast.parse(module_path.read_text(encoding="utf-8-sig"), filename=str(module_path))
    functions = {node.name: node for node in tree.body if isinstance(node, ast.FunctionDef)}
    selected = [functions["_detect_invoice_contour"]]
    import cv2
    import numpy as np
    namespace = {"cv2": cv2, "np": np}
    exec(compile(ast.Module(body=selected, type_ignores=[]), str(module_path), "exec"), namespace)
    return namespace["_detect_invoice_contour"]


def single_crop(image: Image.Image, contour_detector) -> list[Image.Image]:
    import cv2
    array = cv2.cvtColor(np.array(image.convert("RGB")), cv2.COLOR_RGB2BGR)
    gray = cv2.cvtColor(array, cv2.COLOR_BGR2GRAY)
    _, binary = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
    contour = contour_detector(array, binary, image.width, image.height)
    return [image.crop(contour)] if contour else [image]


def evaluate_record(record: dict, engine, splitter, contour_detector, max_pages: int | None, mode: str) -> dict:
    path = Path(record["source"])
    row = {"source": record["source"], "suffix": record["suffix"], "pages": []}
    if record["duplicate_of"]:
        row["skipped_duplicate"] = True
        return row
    try:
        if path.suffix.lower() == ".pdf":
            pages = open_pages(path)
        else:
            with Image.open(path) as image:
                pages = [(0, image.convert("RGB"), "", None)]
        for page_number, image, text_layer, words in pages:
            if max_pages is not None and page_number >= max_pages:
                break
            page_row = {"page": page_number + 1, "size": list(image.size)}
            try:
                if mode == "single":
                    crops = single_crop(image, contour_detector)
                    boxes = []
                elif mode == "auto":
                    crops, boxes = split_with_ocr_guard(
                        image, lambda im: ocr_array(engine, im)[0], splitter, contour_detector)
                else:
                    crops, boxes = splitter(image, return_boxes=True)
                page_row["split_count"] = len(crops)
                all_texts = []
                elapsed = 0.0
                crop_errors = []
                for crop in crops:
                    try:
                        texts, duration = ocr_array(engine, crop)
                        all_texts.extend(texts)
                        elapsed += duration
                    except Exception as exc:
                        crop_errors.append(f"{type(exc).__name__}: {exc}")
                predicted = extract_runtime_fields(all_texts)
                page_row.update({"predicted": predicted, "elapsed_seconds": elapsed,
                                 "crop_errors": crop_errors, "ocr_chars": sum(map(len, all_texts))})
                expected = reference_fields(text_layer, words) if text_layer.strip() else {}
                # A text layer containing multiple invoices is not a single-field reference.
                invoice_ids = re.findall(r"发票号码[:：]?(\d{8,20})", re.sub(r"\s+", "", text_layer))
                if len(set(invoice_ids)) > 1:
                    expected = {}
                if expected and any(expected.values()):
                    page_row["expected"] = expected
                    page_row["field_exact"] = {
                        key: field_equal(key, predicted.get(key), expected.get(key))
                        for key in ("invoice_number", "date", "amount") if expected.get(key)
                    }
                    page_row["all_fields_exact"] = (len(page_row["field_exact"]) == 3 and
                                                    all(page_row["field_exact"].values()))
                page_row["ocr_excerpt"] = "\n".join(all_texts)[:2500]
            except Exception as exc:
                page_row["error"] = f"{type(exc).__name__}: {exc}"
            row["pages"].append(page_row)
    except Exception as exc:
        row["error"] = f"{type(exc).__name__}: {exc}"
    return row


def summarize(rows: list[dict]) -> dict:
    pages = [page for row in rows for page in row.get("pages", [])]
    evaluated = [page for page in pages if "field_exact" in page]
    summary = {
        "files": len(rows), "duplicates_skipped": sum(bool(row.get("skipped_duplicate")) for row in rows),
        "pages": len(pages), "pages_with_reference": len(evaluated),
        "file_errors": sum("error" in row for row in rows),
        "page_errors": sum("error" in page for page in pages),
        "empty_ocr_pages": sum(page.get("ocr_chars", 0) == 0 and "error" not in page for page in pages),
        "multi_split_pages": sum(page.get("split_count", 0) > 1 for page in pages),
    }
    if evaluated:
        complete = [page for page in evaluated if len(page["field_exact"]) == 3]
        summary["complete_reference_pages"] = len(complete)
        for field in ("invoice_number", "date", "amount"):
            field_pages = [page for page in evaluated if field in page["field_exact"]]
            summary[f"{field}_exact_match"] = (
                sum(page["field_exact"][field] for page in field_pages) / len(field_pages)
                if field_pages else None
            )
        summary["all_fields_exact_match"] = (
            sum(page["all_fields_exact"] for page in complete) / len(complete) if complete else None
        )
        single_complete = [page for page in complete if page.get("split_count") == 1]
        summary["single_split_all_fields_exact_match"] = (
            sum(page["all_fields_exact"] for page in single_complete) / len(single_complete)
            if single_complete else None
        )
    durations = sorted(page["elapsed_seconds"] for page in pages if "elapsed_seconds" in page)
    if durations:
        summary["latency_seconds"] = {
            "mean": statistics.mean(durations),
            "p50": durations[int((len(durations) - 1) * .5)],
            "p95": durations[min(len(durations) - 1, math.ceil(len(durations) * .95) - 1)],
        }
    return summary


def select_sample(records: list[dict], count: int) -> list[dict]:
    unique = [record for record in records if not record["duplicate_of"]]
    if count <= 0 or count >= len(unique):
        return records
    # Even sampling preserves the chronological and format diversity of the folder.
    indexes = {round(i * (len(unique) - 1) / (count - 1)) for i in range(count)}
    selected = {unique[index]["source"] for index in indexes}
    return [record for record in records if record["source"] in selected or record["duplicate_of"] in selected]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--output", type=Path, default=ROOT / "datasets/invoice_ocr/local/benchmark")
    parser.add_argument("--engine", default="ppocrv5_mobile")
    parser.add_argument("--mode", choices=("single", "multi", "auto"), default="single")
    parser.add_argument("--sample", type=int, default=0)
    parser.add_argument("--max-pages", type=int, default=2)
    parser.add_argument("--no-expand", action="store_true")
    args = parser.parse_args(argv)
    source = args.source.resolve()
    if not source.is_dir():
        parser.error("source must be a directory")
    work_dir = ROOT / "datasets/invoice_ocr/local"
    work_dir.mkdir(parents=True, exist_ok=True)
    records = build_inventory(source, work_dir, not args.no_expand)
    if not records:
        parser.error("no supported invoice files found")
    selected = select_sample(records, args.sample)
    args.output.mkdir(parents=True, exist_ok=True)
    (args.output / "inventory.json").write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Inventory: {len(records)} supported entries; benchmarking {len(selected)}", flush=True)
    engine = make_engine(args.engine)
    splitter = load_splitter()
    contour_detector = load_contour_detector()
    rows = []
    for index, record in enumerate(selected, 1):
        print(f"[{index}/{len(selected)}] {record['source']}", flush=True)
        rows.append(evaluate_record(record, engine, splitter, contour_detector, args.max_pages, args.mode))
    report = {"source": str(source), "engine": args.engine, "mode": args.mode,
              "summary": summarize(rows), "rows": rows}
    args.output.mkdir(parents=True, exist_ok=True)
    destination = args.output / "report.json"
    destination.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report["summary"], ensure_ascii=False, indent=2))
    print(f"Report: {destination}")
    return 0 if report["summary"]["file_errors"] == 0 and report["summary"]["page_errors"] == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
