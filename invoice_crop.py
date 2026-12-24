"""OCR-guided invoice cropping guards."""
from __future__ import annotations

import re


def extract_invoice_ids(texts) -> set[str]:
    """Extract distinct invoice IDs without mistaking bank IDs for invoice numbers."""
    lines = [str(text).strip() for text in texts if str(text).strip()]
    found = set()
    for index, line in enumerate(lines):
        compact = re.sub(r"\s+", "", line)
        match = re.search(r"发票号码[:：]?(\d{8,20})", compact)
        if match:
            found.add(match.group(1))
            continue
        if compact.endswith(("发票号码", "发票号码:", "发票号码：")) and index + 1 < len(lines):
            following = re.sub(r"\s+", "", lines[index + 1])
            match = re.search(r"(\d{8,20})", following)
            if match:
                found.add(match.group(1))
                continue
        # OCR 偶尔把标签和长号码拆成两行，并在线内保留前几位。
        prefix = re.search(r"发票号码[:：]?(\d{1,7})$", compact)
        if prefix and index + 1 < len(lines):
            following = re.sub(r"\s+", "", lines[index + 1])
            match = re.match(r"(\d{1,20})", following)
            if match:
                combined = prefix.group(1) + match.group(1)
                if 8 <= len(combined) <= 20:
                    found.add(combined)
    return found


def single_contour_crop(image, contour_detector):
    """Crop one invoice, falling back to the original image when uncertain."""
    import cv2
    import numpy as np

    array = cv2.cvtColor(np.array(image.convert("RGB")), cv2.COLOR_RGB2BGR)
    gray = cv2.cvtColor(array, cv2.COLOR_BGR2GRAY)
    _, binary = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
    contour = contour_detector(array, binary, image.width, image.height)
    return ([image.crop(contour)], [contour]) if contour else ([image], [])


def split_with_ocr_guard(image, ocr_texts, splitter, contour_detector):
    """Avoid splitting a single invoice when full-page OCR finds exactly one ID.

    ocr_texts is a callable accepting a PIL image and returning recognized lines.
    Zero detected IDs falls back to the existing geometric splitter.
    """
    invoice_ids = extract_invoice_ids(ocr_texts(image))
    if len(invoice_ids) == 1:
        return single_contour_crop(image, contour_detector)
    return splitter(image, return_boxes=True)
