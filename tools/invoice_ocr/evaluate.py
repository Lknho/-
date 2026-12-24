"""Reproducible local invoice OCR benchmark.

Dataset format: one JSON object per line. See datasets/invoice_ocr/dataset.example.jsonl.
This tool evaluates OCR + deterministic field extraction; it does not train a model.
"""
from __future__ import annotations

import argparse
import csv
import importlib
import json
import math
import re
import statistics
import sys
import time
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Callable, Iterable

ROOT = Path(__file__).resolve().parents[2]
DATA_DIR = ROOT / "datasets" / "invoice_ocr"
REQUIRED_FIELDS = ("invoice_number", "date", "amount")


class DatasetError(ValueError):
    pass


@dataclass(frozen=True)
class EngineSpec:
    name: str
    factory: Callable[[], object]


def load_taxonomy() -> dict:
    return json.loads((DATA_DIR / "taxonomy.json").read_text(encoding="utf-8"))


def normalize_text(value: object) -> str:
    return re.sub(r"\s+", "", str(value or "")).replace("，", ",").replace("：", ":")


def normalize_amount(value: object) -> str:
    text = normalize_text(value).replace("¥", "").replace("￥", "").replace(",", "")
    match = re.search(r"-?\d+(?:\.\d{1,2})?", text)
    return f"{float(match.group()):.2f}" if match else ""


def normalize_date(value: object) -> str:
    text = str(value or "").strip()
    match = re.search(r"(20\d{2})[-/.年](\d{1,2})[-/.月](\d{1,2})", text)
    return f"{match.group(1)}-{int(match.group(2)):02d}-{int(match.group(3)):02d}" if match else ""


def field_equal(field: str, actual: object, expected: object) -> bool:
    if field == "amount":
        left, right = normalize_amount(actual), normalize_amount(expected)
    elif field == "date":
        left, right = normalize_date(actual), normalize_date(expected)
    else:
        left, right = normalize_text(actual), normalize_text(expected)
    return bool(left and right and left == right)


def edit_distance(left: str, right: str) -> int:
    if len(left) < len(right):
        left, right = right, left
    previous = list(range(len(right) + 1))
    for i, char_left in enumerate(left, 1):
        current = [i]
        for j, char_right in enumerate(right, 1):
            current.append(min(current[-1] + 1, previous[j] + 1,
                               previous[j - 1] + (char_left != char_right)))
        previous = current
    return previous[-1]


def cer(actual: str, expected: str) -> float:
    if not expected:
        return 0.0 if not actual else 1.0
    return min(1.0, edit_distance(actual, expected) / len(expected))


def extract_fields(texts: Iterable[str]) -> dict[str, str | None]:
    lines = [str(text).strip() for text in texts if str(text).strip()]
    compact = "\n".join(lines)
    dense = re.sub(r"\s+", "", compact)

    invoice_number = None
    for pattern in (
        r"发票号码[:：]?(\d{20})",
        r"发票号码[:：]?(\d{8})",
        r"号码[:：](\d{6,20})",
    ):
        match = re.search(pattern, dense)
        if match:
            invoice_number = match.group(1)
            break

    invoice_date = None
    for pattern in (
        r"开票日期[:：]?(20\d{2})年(\d{1,2})月(\d{1,2})日",
        r"开票日期[:：]?(20\d{2})[-/](\d{1,2})[-/](\d{1,2})",
    ):
        match = re.search(pattern, dense)
        if match:
            invoice_date = f"{match.group(1)}-{int(match.group(2)):02d}-{int(match.group(3)):02d}"
            break

    amount = None
    for pattern in (
        r"小写[^0-9¥￥]{0,20}?[¥￥]?([0-9][0-9,]*\.?\d{0,2})",
        r"价税合计[^0-9¥￥]{0,30}?[¥￥]?\s*([0-9][0-9,]*\.?\d{0,2})",
        r"[¥￥]\s*([0-9][0-9,]*\.?\d{0,2})",
    ):
        match = re.search(pattern, compact)
        if match:
            amount = match.group(1).replace(",", "")
            break
    return {"invoice_number": invoice_number, "date": invoice_date, "amount": amount}


def load_dataset(path: Path, taxonomy: dict | None = None) -> tuple[list[dict], list[str]]:
    taxonomy = taxonomy or load_taxonomy()
    known_types = {item["id"] for item in taxonomy["types"]}
    records: list[dict] = []
    errors: list[str] = []
    seen_images: set[str] = set()
    for line_number, raw in enumerate(path.read_text(encoding="utf-8-sig").splitlines(), 1):
        if not raw.strip():
            continue
        try:
            record = json.loads(raw)
        except json.JSONDecodeError as exc:
            errors.append(f"line {line_number}: invalid JSON: {exc.msg}")
            continue
        if not isinstance(record, dict):
            errors.append(f"line {line_number}: expected a JSON object")
            continue
        image = record.get("image")
        if not isinstance(image, str) or not image.strip():
            errors.append(f"line {line_number}: image is required")
            continue
        image_path = (path.parent / image).resolve()
        if not image_path.is_file():
            errors.append(f"line {line_number}: image not found: {image}")
        if str(image_path) in seen_images:
            errors.append(f"line {line_number}: duplicate image: {image}")
        seen_images.add(str(image_path))
        if record.get("type") not in known_types:
            errors.append(f"line {line_number}: unknown invoice type: {record.get('type')}")
        if record.get("split") not in {"train", "validation", "test"}:
            errors.append(f"line {line_number}: split must be train, validation or test")
        fields = record.get("fields")
        if not isinstance(fields, dict):
            errors.append(f"line {line_number}: fields object is required")
            continue
        for field in REQUIRED_FIELDS:
            if field not in fields or fields[field] in (None, ""):
                errors.append(f"line {line_number}: fields.{field} is required")
        if not errors or not any(message.startswith(f"line {line_number}:") for message in errors):
            record["_path"] = image_path
            records.append(record)
    return records, errors


def _legacy_engine() -> object:
    module = importlib.import_module("rapidocr_onnxruntime")
    return module.RapidOCR()


def _rapid_engine(model_type: str, version: str = "PPOCRV5") -> object:
    from rapidocr import EngineType, LangDet, LangRec, ModelType, OCRVersion, RapidOCR

    return RapidOCR(params={
        "Det.engine_type": EngineType.ONNXRUNTIME,
        "Det.lang_type": LangDet.CH,
        "Det.model_type": getattr(ModelType, model_type.upper()),
        "Det.ocr_version": getattr(OCRVersion, version),
        "Rec.engine_type": EngineType.ONNXRUNTIME,
        "Rec.lang_type": LangRec.CH,
        "Rec.model_type": getattr(ModelType, model_type.upper()),
        "Rec.ocr_version": getattr(OCRVersion, version),
    })


def make_engine(name: str) -> object:
    if name == "legacy":
        return _legacy_engine()
    if name == "ppocrv5_mobile":
        return _rapid_engine("mobile")
    if name == "ppocrv5_server":
        return _rapid_engine("server")
    raise ValueError(f"unknown engine: {name}")


def ocr_texts(engine: object, image_path: Path) -> list[str]:
    result = engine(str(image_path))
    if result is None:
        return []
    if hasattr(result, "txts"):
        return [str(text) for text in result.txts]
    if isinstance(result, (tuple, list)) and len(result) == 2 and isinstance(result[0], (list, tuple)):
        return [str(line[1]) for line in result[0] if len(line) > 1]
    if isinstance(result, (list, tuple)):
        return [str(line[1]) for line in result if isinstance(line, (list, tuple)) and len(line) > 1]
    raise TypeError(f"unsupported OCR result: {type(result)!r}")


def summarize(rows: list[dict]) -> dict:
    total = len(rows)
    result = {"samples": total, "by_type": {}}
    if not total:
        return result
    for field in REQUIRED_FIELDS:
        result[f"{field}_exact_match"] = sum(row[field]["exact"] for row in rows) / total
        result[f"{field}_mean_cer"] = statistics.mean(row[field]["cer"] for row in rows)
    result["all_fields_exact_match"] = sum(row["all_fields_exact"] for row in rows) / total
    durations = sorted(row["elapsed_seconds"] for row in rows)
    result["latency_seconds"] = {
        "mean": statistics.mean(durations),
        "p50": durations[int((len(durations) - 1) * 0.50)],
        "p95": durations[min(len(durations) - 1, math.ceil(len(durations) * 0.95) - 1)],
        "max": max(durations),
    }
    for invoice_type in sorted({row["type"] for row in rows}):
        subset = [row for row in rows if row["type"] == invoice_type]
        result["by_type"][invoice_type] = {
            "samples": len(subset),
            "all_fields_exact_match": sum(row["all_fields_exact"] for row in subset) / len(subset),
            "amount_exact_match": sum(row["amount"]["exact"] for row in subset) / len(subset),
        }
    return result


def compare_reports(reports: dict[str, dict], tolerance: float = 0.01) -> dict:
    names = list(reports)
    summaries = {name: report.get("summary", report) for name, report in reports.items()}
    verdicts = {}
    for candidate in names:
        if candidate == "legacy":
            continue
        current, baseline = summaries[candidate], summaries["legacy"]
        checks = {}
        for metric in ("all_fields_exact_match", "amount_exact_match"):
            before, after = baseline.get(metric), current.get(metric)
            if before is None or after is None:
                checks[metric] = "not_evaluated"
            else:
                delta = after - before
                checks[metric] = {
                    "baseline": before,
                    "candidate": after,
                    "delta": delta,
                    "passed": delta >= -tolerance,
                }
        # A regression in any evaluated invoice type blocks automatic rollout.
        type_regressions = []
        for invoice_type, values in current.get("by_type", {}).items():
            before_type = baseline.get("by_type", {}).get(invoice_type)
            if not before_type:
                continue
            for metric in ("all_fields_exact_match", "amount_exact_match"):
                delta = values[metric] - before_type[metric]
                if delta < -tolerance:
                    type_regressions.append({"type": invoice_type, "metric": metric, "delta": delta})
        checks["passed"] = bool(checks) and all(
            isinstance(value, dict) and value.get("passed") is True for value in checks.values()
        ) and not type_regressions
        checks["type_regressions"] = type_regressions
        verdicts[candidate] = checks
    return verdicts


def run_engine(name: str, records: list[dict]) -> dict:
    engine = make_engine(name)
    rows = []
    for record in records:
        started = time.perf_counter()
        try:
            texts = ocr_texts(engine, record["_path"])
            error = None
        except Exception as exc:
            texts = []
            error = f"{type(exc).__name__}: {exc}"
        elapsed = time.perf_counter() - started
        predicted = extract_fields(texts)
        row = {"image": record["image"], "type": record["type"],
               "elapsed_seconds": elapsed, "predicted": predicted, "error": error}
        all_exact = error is None
        for field in REQUIRED_FIELDS:
            expected = record["fields"][field]
            actual = predicted[field]
            exact = error is None and field_equal(field, actual, expected)
            row[field] = {"expected": expected, "actual": actual, "exact": exact,
                          "cer": cer(normalize_amount(actual) if field == "amount" else
                                     normalize_date(actual) if field == "date" else
                                     normalize_text(actual),
                                     normalize_amount(expected) if field == "amount" else
                                     normalize_date(expected) if field == "date" else
                                     normalize_text(expected))}
            all_exact = all_exact and exact
        row["all_fields_exact"] = all_exact
        rows.append(row)
    return {"engine": name, "summary": summarize(rows), "rows": rows}


def write_csv(report: dict, destination: Path) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    with destination.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["image", "type", "engine", "elapsed_seconds", "error",
                         "expected_invoice_number", "actual_invoice_number", "invoice_number_exact",
                         "expected_date", "actual_date", "date_exact",
                         "expected_amount", "actual_amount", "amount_exact", "all_fields_exact"])
        for row in report["rows"]:
            writer.writerow([row["image"], row["type"], report["engine"], row["elapsed_seconds"],
                             row["error"], row["invoice_number"]["expected"], row["invoice_number"]["actual"],
                             row["invoice_number"]["exact"], row["date"]["expected"], row["date"]["actual"],
                             row["date"]["exact"], row["amount"]["expected"], row["amount"]["actual"],
                             row["amount"]["exact"], row["all_fields_exact"]])


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--dataset", type=Path, required=True)
    parser.add_argument("--engines", default="legacy,ppocrv5_mobile,ppocrv5_server")
    parser.add_argument("--output", type=Path, default=ROOT / "datasets" / "invoice_ocr" / "results")
    parser.add_argument("--validate-only", action="store_true")
    parser.add_argument("--limit", type=int)
    args = parser.parse_args(argv)
    try:
        records, errors = load_dataset(args.dataset)
    except OSError as exc:
        print(f"Dataset error: {exc}", file=sys.stderr)
        return 2
    if errors:
        for error in errors:
            print(f"Dataset error: {error}", file=sys.stderr)
        return 2
    if not records:
        print("Dataset contains no valid samples", file=sys.stderr)
        return 2
    print(f"Validated {len(records)} samples")
    if args.validate_only:
        return 0
    if args.limit:
        records = records[:args.limit]
    reports = {}
    for name in [item.strip() for item in args.engines.split(",") if item.strip()]:
        print(f"Running {name} on {len(records)} samples...", flush=True)
        report = run_engine(name, records)
        reports[name] = report
        write_csv(report, args.output / f"{name}.csv")
        summary = report["summary"]
        print(f"  all-fields exact: {summary['all_fields_exact_match']:.2%}; "
              f"amount exact: {summary['amount_exact_match']:.2%}")
    comparison = compare_reports(reports)
    result = {"dataset": str(args.dataset.resolve()), "sample_count": len(records),
              "reports": reports, "comparison": comparison}
    args.output.mkdir(parents=True, exist_ok=True)
    (args.output / "report.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Report: {args.output / 'report.json'}")
    if comparison:
        for name, verdict in comparison.items():
            print(f"Rollout gate {name}: {'PASS' if verdict['passed'] else 'FAIL'}")
        return 0 if all(verdict["passed"] for verdict in comparison.values()) else 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
