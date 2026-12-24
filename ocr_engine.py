"""OCR engine adapter with PP-OCRv5 preference and legacy fallback."""
from __future__ import annotations

import time


def normalize_rapid_result(result) -> list:
    """Convert RapidOCR result objects to the legacy [box, text, score] shape."""
    if result is None:
        return []
    if hasattr(result, "txts"):
        boxes = getattr(result, "boxes", None)
        scores = getattr(result, "scores", None)
        if boxes is None:
            boxes = [[] for _ in result.txts]
        if scores is None:
            scores = [1.0 for _ in result.txts]
        return [[boxes[index], str(text), scores[index]]
                for index, text in enumerate(result.txts)]
    return result


class RapidOcrAdapter:
    """Callable compatible with rapidocr_onnxruntime.RapidOCR."""

    def __init__(self):
        from rapidocr import EngineType, LangDet, LangRec, ModelType, OCRVersion, RapidOCR

        self._engine = RapidOCR(params={
            "Det.engine_type": EngineType.ONNXRUNTIME,
            "Det.lang_type": LangDet.CH,
            "Det.model_type": ModelType.MOBILE,
            "Det.ocr_version": OCRVersion.PPOCRV5,
            "Rec.engine_type": EngineType.ONNXRUNTIME,
            "Rec.lang_type": LangRec.CH,
            "Rec.model_type": ModelType.MOBILE,
            "Rec.ocr_version": OCRVersion.PPOCRV5,
        })

    def __call__(self, source):
        started = time.perf_counter()
        result = self._engine(source)
        elapsed = time.perf_counter() - started
        return normalize_rapid_result(result), elapsed


def create_ocr_engine():
    """Prefer PP-OCRv5 mobile on CPU; fall back to the project's legacy engine."""
    try:
        return RapidOcrAdapter()
    except Exception:
        from rapidocr_onnxruntime import RapidOCR
        return RapidOCR()
