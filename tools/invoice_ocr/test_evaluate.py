import json
import sys
import tempfile
import unittest
from pathlib import Path

TOOLS = Path(__file__).resolve().parent
sys.path.insert(0, str(TOOLS))

import evaluate


class NormalizationTests(unittest.TestCase):
    def test_amount_normalization(self):
        self.assertEqual(evaluate.normalize_amount("￥1,234.50"), "1234.50")
        self.assertEqual(evaluate.normalize_amount("100"), "100.00")
        self.assertEqual(evaluate.normalize_amount("no amount"), "")

    def test_date_normalization(self):
        self.assertEqual(evaluate.normalize_date("2026年1月2日"), "2026-01-02")
        self.assertEqual(evaluate.normalize_date("2026/12/24"), "2026-12-24")
        self.assertEqual(evaluate.normalize_date("bad"), "")

    def test_field_equality_requires_nonempty_values(self):
        self.assertFalse(evaluate.field_equal("invoice_number", "", ""))
        self.assertTrue(evaluate.field_equal("invoice_number", "1234 5678", "12345678"))

    def test_cer(self):
        self.assertEqual(evaluate.cer("1234", "1234"), 0.0)
        self.assertGreater(evaluate.cer("1235", "1234"), 0)


class ExtractionTests(unittest.TestCase):
    def test_extracts_key_fields(self):
        texts = ["电子发票（普通发票）", "发票号码:26411000000000000001",
                 "开票日期:2026年12月24日", "价税合计（大写）壹佰圆整",
                 "（小写）￥100.00"]
        self.assertEqual(evaluate.extract_fields(texts), {
            "invoice_number": "26411000000000000001",
            "date": "2026-12-24",
            "amount": "100.00",
        })

    def test_does_not_treat_any_number_as_invoice_number(self):
        result = evaluate.extract_fields(["出租车发票", "金额：35.00元"])
        self.assertIsNone(result["invoice_number"])


class DatasetTests(unittest.TestCase):
    def test_rejects_missing_image_and_unknown_type(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "data.jsonl"
            path.write_text(json.dumps({"image": "missing.jpg", "type": "unknown", "split": "test",
                                        "fields": {"invoice_number": "1", "date": "2026-01-01", "amount": "1"}}),
                            encoding="utf-8")
            records, errors = evaluate.load_dataset(path)
            self.assertEqual(records, [])
            self.assertTrue(any("image not found" in error for error in errors))
            self.assertTrue(any("unknown invoice type" in error for error in errors))


class ComparisonTests(unittest.TestCase):
    def test_regression_blocks_rollout(self):
        baseline = {"all_fields_exact_match": 0.90, "amount_exact_match": 0.95,
                    "by_type": {"taxi": {"all_fields_exact_match": 0.90, "amount_exact_match": 0.95}}}
        candidate = {"all_fields_exact_match": 0.92, "amount_exact_match": 0.94,
                     "by_type": {"taxi": {"all_fields_exact_match": 0.80, "amount_exact_match": 0.95}}}
        verdict = evaluate.compare_reports({"legacy": baseline, "candidate": candidate})["candidate"]
        self.assertFalse(verdict["passed"])
        self.assertTrue(verdict["type_regressions"])

    def test_improvement_passes(self):
        baseline = {"all_fields_exact_match": 0.80, "amount_exact_match": 0.85, "by_type": {}}
        candidate = {"all_fields_exact_match": 0.90, "amount_exact_match": 0.95, "by_type": {}}
        self.assertTrue(evaluate.compare_reports({"legacy": baseline, "candidate": candidate})["candidate"]["passed"])

    def test_full_reports_are_unwrapped(self):
        baseline = {"summary": {"all_fields_exact_match": 0.80, "amount_exact_match": 0.85, "by_type": {}}}
        candidate = {"summary": {"all_fields_exact_match": 0.90, "amount_exact_match": 0.95, "by_type": {}}}
        self.assertTrue(evaluate.compare_reports({"legacy": baseline, "candidate": candidate})["candidate"]["passed"])


if __name__ == "__main__":
    unittest.main()
