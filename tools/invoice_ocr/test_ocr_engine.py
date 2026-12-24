import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
from ocr_engine import normalize_rapid_result


class OcrAdapterTests(unittest.TestCase):
    def test_normalizes_new_result_object(self):
        result = SimpleNamespace(
            txts=["发票号码：12345678", "￥10.00"],
            boxes=[[[0, 0], [1, 1]], [[2, 2], [3, 3]]],
            scores=[0.99, 0.98],
        )
        self.assertEqual([
            [[[0, 0], [1, 1]], "发票号码：12345678", 0.99],
            [[[2, 2], [3, 3]], "￥10.00", 0.98],
        ], normalize_rapid_result(result))

    def test_preserves_legacy_result(self):
        legacy = [[[[0, 0]], "text", 0.9]]
        self.assertIs(legacy, normalize_rapid_result(legacy))
        self.assertEqual([], normalize_rapid_result(None))


if __name__ == "__main__":
    unittest.main()
