import unittest

from PIL import Image, ImageDraw

from evaluate_crop import load_splitter


class FullPageInvoiceRegressionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.splitter = staticmethod(load_splitter())

    def test_full_page_digital_invoice_is_not_split_into_table_cells(self):
        image = Image.new("RGB", (1200, 800), "white")
        draw = ImageDraw.Draw(image)
        draw.rectangle((5, 5, 1194, 794), outline="black", width=3)
        for y in (180, 260, 340, 420, 500, 580, 660):
            draw.line((40, y, 1160, y), fill="black", width=2)
        for x in (300, 600, 900):
            draw.line((x, 180, x, 660), fill="black", width=2)
        crops, boxes = self.splitter(image, return_boxes=True)
        self.assertEqual(1, len(crops))
        self.assertEqual(1, len(boxes))


if __name__ == "__main__":
    unittest.main()
