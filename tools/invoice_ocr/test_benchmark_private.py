import tempfile
import unittest
import zipfile
from pathlib import Path

import benchmark_private


class InventoryTests(unittest.TestCase):
    def test_duplicate_content_is_kept_once(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "source"
            source.mkdir()
            (source / "a.jpg").write_bytes(b"same invoice")
            (source / "b.jpg").write_bytes(b"same invoice")
            (source / "c.pdf").write_bytes(b"different invoice")
            records = benchmark_private.build_inventory(source, root / "work")
            self.assertEqual(3, len(records))
            self.assertEqual(1, sum(bool(row["duplicate_of"]) for row in records))

    def test_archive_path_traversal_is_rejected(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            archive = root / "bad.zip"
            with zipfile.ZipFile(archive, "w") as handle:
                handle.writestr("../escape.txt", "bad")
            with self.assertRaises(ValueError):
                benchmark_private.safe_extract(archive, root / "out")

    def test_even_sample_keeps_both_ends(self):
        records = [{"source": str(index), "duplicate_of": None} for index in range(10)]
        selected = benchmark_private.select_sample(records, 3)
        self.assertEqual(["0", "4", "9"], [row["source"] for row in selected])

    def test_summary_handles_empty_report(self):
        summary = benchmark_private.summarize([])
        self.assertEqual(0, summary["files"])
        self.assertNotIn("all_fields_exact_match", summary)

    def test_partial_reference_is_not_counted_as_field_failure(self):
        page = {"field_exact": {"invoice_number": True, "amount": True},
                "all_fields_exact": False, "split_count": 1, "elapsed_seconds": 1.0}
        summary = benchmark_private.summarize([{"pages": [page]}])
        self.assertEqual(1.0, summary["invoice_number_exact_match"])
        self.assertIsNone(summary["date_exact_match"])
        self.assertIsNone(summary["all_fields_exact_match"])

    def test_reference_does_not_use_invoice_number_as_amount(self):
        text = "发票号码：\n价税合计（大写）\n（小写）\n24352000000054447095\n¥1881.19"
        fields = benchmark_private.reference_fields(text)
        self.assertEqual("1881.19", fields["amount"])

    def test_reference_uses_coordinates_for_invoice_number(self):
        text = "发票号码：\n24352000000062458373\n银行账号：35050161490000000461"
        words = [
            (438, 31, 484, 41, "发票号码："),
            (481, 31, 572, 41, "24352000000062458373"),
            (100, 100, 200, 110, "35050161490000000461"),
        ]
        self.assertEqual("24352000000062458373", benchmark_private.reference_fields(text, words)["invoice_number"])

    def test_reference_uses_topmost_id_when_labels_are_garbled(self):
        text = "garbled labels 35050164760700001263 61658432"
        words = [
            (100, 100, 200, 110, "35050164760700001263"),
            (400, 30, 460, 40, "61658432"),
        ]
        self.assertEqual("61658432", benchmark_private.reference_fields(text, words)["invoice_number"])

    def test_reference_uses_coordinates_for_total(self):
        text = "价税合计（大写）\n（小写）\n¥495.05\n¥500.00"
        words = [
            (400, 280, 445, 290, "（小写）"),
            (440, 276, 481, 290, "¥500.00"),
            (401, 259, 436, 272, "¥495.05"),
        ]
        self.assertEqual("500.00", benchmark_private.reference_fields(text, words)["amount"])

    def test_reference_extracts_railway_ticket_fields(self):
        text = "发票号码：12345678\n乘车日期：2024年05月01日\n票价：\n¥53.50"
        fields = benchmark_private.reference_fields(text)
        self.assertEqual({"invoice_number": "12345678", "date": "2024-05-01", "amount": "53.50"}, fields)


if __name__ == "__main__":
    unittest.main()
