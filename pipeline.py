"""API-to-spreadsheet pipeline demo.

Ingests JSON records (local file by default, or a URL via --url using only
the standard library), flattens nested fields, validates the schema,
deduplicates by id keeping the latest updated_at, quarantines invalid
records with reasons instead of crashing, and writes a formatted Excel
workbook plus a run summary.

Idempotent: re-running on the same payload produces the same records and a
stable run id derived from the payload hash.

Usage:
    python pipeline.py
    python pipeline.py --input data/sample_payload.json
    python pipeline.py --url https://example.com/api/orders.json
"""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_INPUT = BASE_DIR / "data" / "sample_payload.json"
DEFAULT_OUTPUT = BASE_DIR / "output" / "pipeline_report.xlsx"

ALLOWED_STATUSES = {"pending", "paid", "shipped", "cancelled", "refunded"}

# Flattened output columns, in order.
COLUMNS = [
    "id",
    "customer_name",
    "customer_email",
    "customer_city",
    "amount",
    "currency",
    "status",
    "payment_method",
    "payment_channel",
    "updated_at",
]

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")


def fetch_payload(source: str, is_url: bool) -> bytes:
    """Return raw payload bytes from a URL (stdlib urllib) or a local file."""
    if is_url:
        request = urllib.request.Request(
            source, headers={"User-Agent": "api-to-spreadsheet-pipeline/1.0"}
        )
        with urllib.request.urlopen(request, timeout=30) as response:
            return response.read()
    return Path(source).read_bytes()


def parse_payload(raw: bytes) -> list:
    """Accept either a bare JSON list or an object with a 'records' list."""
    data = json.loads(raw.decode("utf-8"))
    if isinstance(data, dict):
        data = data.get("records")
    if not isinstance(data, list):
        raise ValueError("payload must be a JSON list or an object with a 'records' list")
    return data


def flatten(record: dict) -> dict:
    """Flatten the nested customer/payment objects into flat columns."""
    customer = record.get("customer") or {}
    payment = record.get("payment") or {}
    return {
        "id": record.get("id"),
        "customer_name": customer.get("name"),
        "customer_email": customer.get("email"),
        "customer_city": customer.get("city"),
        "amount": record.get("amount"),
        "currency": record.get("currency"),
        "status": record.get("status"),
        "payment_method": payment.get("method"),
        "payment_channel": payment.get("channel"),
        "updated_at": record.get("updated_at"),
    }


def parse_timestamp(value) -> datetime | None:
    if not isinstance(value, str):
        return None
    try:
        return datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError:
        return None


def validate(record) -> list[str]:
    """Return a list of validation problems; empty means the record is valid."""
    if not isinstance(record, dict):
        return ["record is not a JSON object"]

    problems = []
    flat = flatten(record)

    if not isinstance(flat["id"], str) or not flat["id"].strip():
        problems.append("id is required and must be a non-empty string")
    if not isinstance(flat["customer_name"], str) or not flat["customer_name"].strip():
        problems.append("customer.name is required")
    email = flat["customer_email"]
    if not isinstance(email, str) or "@" not in email:
        problems.append("customer.email is required and must contain '@'")

    amount = flat["amount"]
    if isinstance(amount, bool) or not isinstance(amount, (int, float)):
        problems.append("amount is required and must be a number")
    elif amount <= 0:
        problems.append("amount must be greater than 0")

    currency = flat["currency"]
    if not isinstance(currency, str) or len(currency) != 3 or not currency.isalpha():
        problems.append("currency is required and must be a 3-letter code")

    if flat["status"] not in ALLOWED_STATUSES:
        problems.append(
            f"status must be one of {sorted(ALLOWED_STATUSES)}, got {flat['status']!r}"
        )

    if parse_timestamp(flat["updated_at"]) is None:
        problems.append("updated_at is required and must be an ISO 8601 timestamp")

    return problems


def process(records: list) -> tuple[list[dict], list[dict], int]:
    """Validate, quarantine, and deduplicate.

    Returns (clean_records, quarantined, duplicates_removed). Clean records
    are flattened, one per id (latest updated_at wins), sorted by id so the
    output is stable across runs.
    """
    quarantined = []
    best_by_id: dict[str, tuple[datetime, int, dict]] = {}
    valid_count = 0

    for index, record in enumerate(records):
        problems = validate(record)
        if problems:
            quarantined.append(
                {
                    "record_index": index,
                    "id": record.get("id") if isinstance(record, dict) else None,
                    "reasons": "; ".join(problems),
                    "raw_json": json.dumps(record, ensure_ascii=False, sort_keys=True),
                }
            )
            continue

        valid_count += 1
        flat = flatten(record)
        stamp = parse_timestamp(flat["updated_at"])
        current = best_by_id.get(flat["id"])
        # Latest updated_at wins; on a tie the later occurrence wins.
        if current is None or (stamp, index) >= (current[0], current[1]):
            best_by_id[flat["id"]] = (stamp, index, flat)

    clean = [best_by_id[key][2] for key in sorted(best_by_id)]
    duplicates_removed = valid_count - len(clean)
    return clean, quarantined, duplicates_removed


def style_header(sheet, width: int) -> None:
    for col in range(1, width + 1):
        cell = sheet.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(width)}1"


def write_workbook(path: Path, clean: list[dict], quarantined: list[dict], audit: dict) -> None:
    workbook = Workbook()

    records_sheet = workbook.active
    records_sheet.title = "Records"
    records_sheet.append(COLUMNS)
    for row in clean:
        records_sheet.append([row[col] for col in COLUMNS])
    style_header(records_sheet, len(COLUMNS))
    widths = [12, 22, 28, 16, 14, 10, 12, 16, 16, 22]
    for i, width in enumerate(widths, start=1):
        records_sheet.column_dimensions[get_column_letter(i)].width = width
    amount_col = COLUMNS.index("amount") + 1
    for row in range(2, len(clean) + 2):
        records_sheet.cell(row=row, column=amount_col).number_format = "#,##0"

    quarantine_sheet = workbook.create_sheet("Quarantine")
    quarantine_sheet.append(["record_index", "id", "reasons", "raw_json"])
    for item in quarantined:
        quarantine_sheet.append(
            [item["record_index"], item["id"], item["reasons"], item["raw_json"]]
        )
    style_header(quarantine_sheet, 4)
    for i, width in enumerate([14, 12, 50, 80], start=1):
        quarantine_sheet.column_dimensions[get_column_letter(i)].width = width

    audit_sheet = workbook.create_sheet("Audit_Log")
    audit_sheet.append(["key", "value"])
    for key, value in audit.items():
        audit_sheet.append([key, value])
    style_header(audit_sheet, 2)
    audit_sheet.column_dimensions["A"].width = 24
    audit_sheet.column_dimensions["B"].width = 90

    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def run(source: str, is_url: bool, output: Path) -> dict:
    raw = fetch_payload(source, is_url)
    run_id = hashlib.sha256(raw).hexdigest()[:12]
    records = parse_payload(raw)
    clean, quarantined, duplicates_removed = process(records)

    summary = {
        "run_id": run_id,
        "source": source,
        "records_received": len(records),
        "records_written": len(clean),
        "duplicates_removed": duplicates_removed,
        "records_quarantined": len(quarantined),
        "total_amount_written": sum(row["amount"] for row in clean),
    }
    audit = {
        "run_id": run_id,
        "generated_at_utc": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "source": source,
        "summary_json": json.dumps(summary, sort_keys=True),
    }
    write_workbook(output, clean, quarantined, audit)
    summary["output"] = str(output)
    return summary


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "--input",
        default=str(DEFAULT_INPUT),
        help="local JSON payload file (default: data/sample_payload.json)",
    )
    parser.add_argument(
        "--url",
        default=None,
        help="fetch the JSON payload from this URL instead of a local file",
    )
    parser.add_argument(
        "--output",
        default=str(DEFAULT_OUTPUT),
        help="Excel workbook to write (default: output/pipeline_report.xlsx)",
    )
    args = parser.parse_args(argv)

    source = args.url if args.url else args.input
    try:
        summary = run(source, is_url=bool(args.url), output=Path(args.output))
    except (OSError, ValueError) as exc:
        print(f"pipeline failed: {exc}", file=sys.stderr)
        return 1

    print(f"run_id:              {summary['run_id']}")
    print(f"source:              {summary['source']}")
    print(f"records received:    {summary['records_received']}")
    print(f"records written:     {summary['records_written']}")
    print(f"duplicates removed:  {summary['duplicates_removed']}")
    print(f"records quarantined: {summary['records_quarantined']}")
    print(f"total amount:        {summary['total_amount_written']:,}")
    print(f"output:              {summary['output']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
