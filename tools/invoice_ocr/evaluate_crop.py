"""Evaluate invoice cropping against annotated bounding boxes."""
from __future__ import annotations

import argparse
import ast
import json
import math
import os
import re
import statistics
import sys
import time
from pathlib import Path

import cv2
import numpy as np
from PIL import Image

from evaluate import ROOT, load_dataset


def iou(box_a, box_b) -> float:
    ax1, ay1, ax2, ay2 = map(float, box_a)
    bx1, by1, bx2, by2 = map(float, box_b)
    intersection = max(0.0, min(ax2, bx2) - max(ax1, bx1)) * max(0.0, min(ay2, by2) - max(ay1, by1))
    union = (ax2 - ax1) * (ay2 - ay1) + (bx2 - bx1) * (by2 - by1) - intersection
    return intersection / union if union > 0 else 0.0


def match_boxes(expected: list, predicted: list, threshold: float = 0.5) -> list[tuple[int, int, float]]:
    candidates = sorted(((iou(box_a, box_b), i, j)
                         for i, box_a in enumerate(expected) for j, box_b in enumerate(predicted)),
                        reverse=True)
    used_expected, used_predicted, matches = set(), set(), []
    for score, i, j in candidates:
        if score < threshold or i in used_expected or j in used_predicted:
            continue
        used_expected.add(i)
        used_predicted.add(j)
        matches.append((i, j, score))
    return matches


def load_splitter():
    """Load only the image-cropping function closure, without importing the GUI app."""
    module_path = ROOT / "finance_app.py"
    tree = ast.parse(module_path.read_text(encoding="utf-8-sig"), filename=str(module_path))
    functions = {node.name: node for node in tree.body if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))}
    required = set()

    def collect(name: str) -> None:
        if name in required or name not in functions:
            return
        required.add(name)
        for node in ast.walk(functions[name]):
            if isinstance(node, ast.Call) and isinstance(node.func, ast.Name):
                collect(node.func.id)

    collect("split_invoice_image")
    selected = [node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name in required]
    namespace = {
        "cv2": cv2, "np": np, "Image": Image, "math": math, "os": os, "re": re,
        "sys": sys, "time": time,
        "_log_ocr_error": lambda message: None,
    }
    exec(compile(ast.Module(body=selected, type_ignores=[]), str(module_path), "exec"), namespace)
    if "split_invoice_image" not in namespace:
        raise RuntimeError("split_invoice_image was not found")
    return namespace["split_invoice_image"]


def evaluate(records: list[dict]) -> dict:
    splitter = load_splitter()
    rows = []
    for record in records:
        expected = record.get("boxes")
        if not isinstance(expected, list) or not expected:
            raise ValueError(f"{record['image']}: crop evaluation requires non-empty boxes")
        expected_count = int(record.get("expected_count", len(expected)))
        if expected_count != len(expected):
            raise ValueError(f"{record['image']}: expected_count must equal number of boxes")
        with Image.open(record["_path"]) as image:
            _, predicted = splitter(image.convert("RGB"), return_boxes=True)
        matches = match_boxes(expected, predicted)
        matched_expected = {item[0] for item in matches}
        matched_predicted = {item[1] for item in matches}
        rows.append({
            "image": record["image"], "type": record["type"],
            "expected_count": expected_count, "predicted_count": len(predicted),
            "count_exact": expected_count == len(predicted),
            "matched_count": len(matches),
            "detection_recall": len(matches) / expected_count,
            "precision": len(matches) / len(predicted) if predicted else 0.0,
            "mean_iou": statistics.mean(item[2] for item in matches) if matches else 0.0,
            "tight_crop_rate": sum(item[2] >= 0.9 for item in matches) / expected_count,
            "false_split_count": len(predicted) - len(matched_predicted),
            "missed_count": expected_count - len(matched_expected),
        })
    count = len(rows)
    return {
        "samples": count,
        "count_accuracy": sum(row["count_exact"] for row in rows) / count,
        "mean_detection_recall": statistics.mean(row["detection_recall"] for row in rows),
        "mean_precision": statistics.mean(row["precision"] for row in rows),
        "mean_matched_iou": statistics.mean(row["mean_iou"] for row in rows),
        "tight_crop_rate": statistics.mean(row["tight_crop_rate"] for row in rows),
        "total_false_splits": sum(row["false_split_count"] for row in rows),
        "total_missed": sum(row["missed_count"] for row in rows),
        "rows": rows,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--dataset", type=Path, required=True)
    parser.add_argument("--output", type=Path, default=ROOT / "datasets" / "invoice_ocr" / "results" / "crop_report.json")
    args = parser.parse_args(argv)
    records, errors = load_dataset(args.dataset)
    if errors:
        print("\n".join(errors), file=sys.stderr)
        return 2
    if not records:
        print("Dataset contains no valid samples", file=sys.stderr)
        return 2
    report = evaluate(records)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({key: value for key, value in report.items() if key != "rows"}, ensure_ascii=False, indent=2))
    print(f"Report: {args.output}")
    # Release gate: no missed invoices, no false splits and exact counts on every sample.
    return 0 if report["total_missed"] == 0 and report["total_false_splits"] == 0 and report["count_accuracy"] == 1.0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
