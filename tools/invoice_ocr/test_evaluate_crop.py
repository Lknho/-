import sys
import unittest
from pathlib import Path

TOOLS = Path(__file__).resolve().parent
sys.path.insert(0, str(TOOLS))

from evaluate_crop import iou, match_boxes


class CropMetricTests(unittest.TestCase):
    def test_iou_identical_and_disjoint(self):
        self.assertEqual(iou([0, 0, 10, 10], [0, 0, 10, 10]), 1.0)
        self.assertEqual(iou([0, 0, 10, 10], [20, 20, 30, 30]), 0.0)

    def test_matching_is_one_to_one(self):
        expected = [[0, 0, 10, 10], [20, 0, 30, 10]]
        predicted = [[0, 0, 10, 10], [0, 0, 10, 10], [20, 0, 30, 10]]
        matches = match_boxes(expected, predicted)
        self.assertEqual(len(matches), 2)
        self.assertEqual(len({item[0] for item in matches}), 2)
        self.assertEqual(len({item[1] for item in matches}), 2)

    def test_low_overlap_is_not_matched(self):
        self.assertEqual(match_boxes([[0, 0, 10, 10]], [[9, 0, 19, 10]]), [])


if __name__ == "__main__":
    unittest.main()
