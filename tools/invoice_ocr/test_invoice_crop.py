import sys
import unittest
from pathlib import Path

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
from invoice_crop import extract_invoice_ids, split_with_ocr_guard


class InvoiceIdTests(unittest.TestCase):
    def test_extracts_same_line_and_next_line_ids(self):
        texts = ["发票号码：24352000000062458373", "发票号码", "44379337"]
        self.assertEqual({"24352000000062458373", "44379337"}, extract_invoice_ids(texts))

    def test_combines_number_split_across_lines(self):
        self.assertEqual({"25357000000109675930"}, extract_invoice_ids(
            ["发票号码：2", "5357000000109675930"]
        ))

    def test_ignores_bank_account_and_taxpayer_ids(self):
        texts = ["银行账号：35050161490000000461", "纳税人识别号：91350102MAD0FCML7E"]
        self.assertEqual(set(), extract_invoice_ids(texts))


class CropGuardTests(unittest.TestCase):
    def test_one_id_uses_contour_instead_of_splitter(self):
        image = Image.new("RGB", (10, 10), "white")
        contour = (1, 2, 8, 8)

        def contour_detector(*args):
            return contour

        def splitter(*args, **kwargs):
            raise AssertionError("splitter should not run")

        crops, boxes = split_with_ocr_guard(
            image, lambda image: ["发票号码：12345678"], splitter, contour_detector
        )
        self.assertEqual(1, len(crops))
        self.assertEqual([contour], boxes)

    def test_multiple_ids_use_splitter(self):
        def splitter(image, return_boxes=False):
            return ["a", "b"], [(0, 0, 1, 1), (2, 2, 3, 3)]

        crops, boxes = split_with_ocr_guard(
            object(), lambda image: ["发票号码：12345678", "发票号码：87654321"],
            splitter, lambda *args: None
        )
        self.assertEqual(2, len(crops))
        self.assertEqual(2, len(boxes))


if __name__ == "__main__":
    unittest.main()
