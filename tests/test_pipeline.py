import json
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from openpyxl import load_workbook

import pipeline


def make_record(record_id="ORD-1", amount=100000, status="paid",
                updated_at="2026-12-20T09:00:00+07:00"):
    return {
        "id": record_id,
        "customer": {"name": "Test User", "email": "test@example.com", "city": "Semarang"},
        "amount": amount,
        "currency": "IDR",
        "status": status,
        "payment": {"method": "qris", "channel": "app"},
        "updated_at": updated_at,
    }


class TestPipeline(unittest.TestCase):
    def test_sample_payload_numbers(self):
        raw = pipeline.DEFAULT_INPUT.read_bytes()
        records = pipeline.parse_payload(raw)
        clean, quarantined, duplicates_removed = pipeline.process(records)
        self.assertEqual(len(records), 14)
        self.assertEqual(len(clean), 10)
        self.assertEqual(duplicates_removed, 3)
        self.assertEqual(len(quarantined), 1)
        self.assertEqual(sum(row["amount"] for row in clean), 2259000)

    def test_dedupe_keeps_latest_updated_at(self):
        records = [
            make_record(status="pending", amount=100000,
                        updated_at="2026-12-20T09:00:00+07:00"),
            make_record(status="shipped", amount=105000,
                        updated_at="2026-12-21T09:00:00+07:00"),
            make_record(status="paid", amount=100000,
                        updated_at="2026-12-20T12:00:00+07:00"),
        ]
        clean, quarantined, duplicates_removed = pipeline.process(records)
        self.assertEqual(len(clean), 1)
        self.assertEqual(duplicates_removed, 2)
        self.assertEqual(quarantined, [])
        self.assertEqual(clean[0]["status"], "shipped")
        self.assertEqual(clean[0]["amount"], 105000)

    def test_invalid_record_is_quarantined_with_reasons(self):
        bad = make_record(record_id="ORD-BAD", status="unknown_status")
        del bad["amount"]
        clean, quarantined, _ = pipeline.process([make_record(), bad])
        self.assertEqual(len(clean), 1)
        self.assertEqual(len(quarantined), 1)
        self.assertEqual(quarantined[0]["id"], "ORD-BAD")
        self.assertIn("amount is required", quarantined[0]["reasons"])
        self.assertIn("status must be one of", quarantined[0]["reasons"])

    def test_flatten_nested_fields(self):
        flat = pipeline.flatten(make_record())
        self.assertEqual(flat["customer_name"], "Test User")
        self.assertEqual(flat["customer_city"], "Semarang")
        self.assertEqual(flat["payment_method"], "qris")
        self.assertEqual(flat["payment_channel"], "app")

    def test_run_is_idempotent_and_writes_workbook(self):
        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / "report.xlsx"
            first = pipeline.run(str(pipeline.DEFAULT_INPUT), False, output)
            second = pipeline.run(str(pipeline.DEFAULT_INPUT), False, output)
            self.assertEqual(first["run_id"], second["run_id"])
            self.assertEqual(first["records_written"], second["records_written"])
            workbook = load_workbook(output)
            self.assertEqual(
                workbook.sheetnames, ["Records", "Quarantine", "Audit_Log"]
            )
            self.assertEqual(workbook["Records"].max_row, 11)  # header + 10
            self.assertEqual(workbook["Quarantine"].max_row, 2)  # header + 1

    def test_parse_bare_list_payload(self):
        raw = json.dumps([make_record()]).encode("utf-8")
        self.assertEqual(len(pipeline.parse_payload(raw)), 1)


if __name__ == "__main__":
    unittest.main()
