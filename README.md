# API-to-Spreadsheet Pipeline

A small, stdlib-first Python pipeline that turns JSON API records into a
clean, formatted Excel workbook — without crashing on the first bad record.

It ingests a payload (local file by default, or a URL), flattens nested
fields, validates the schema, deduplicates by `id` keeping the latest
`updated_at`, quarantines invalid records with human-readable reasons, and
writes an Excel report with an audit log.

> **Honest framing:** this is a portfolio demo built on synthetic data. The
> sample payload is fictional; no real API, credentials, or customer data
> are involved. The patterns — schema validation, quarantine instead of
> crash, idempotent re-runs, audit trails — are the ones I use in
> production data-automation work.

## Sample run (verified)

The bundled payload plants the messy cases on purpose: `ORD-1003` appears
three times with evolving status, `ORD-1007` twice, and `ORD-1011` is
missing its `amount`.

```
$ python pipeline.py
run_id:              e6404419dd76
records received:    14
records written:     10
duplicates removed:  3
records quarantined: 1
total amount:        2,259,000
output:              output/pipeline_report.xlsx
```

`ORD-1003` resolves to its latest version (`shipped`, IDR 185,000), and
`ORD-1011` lands in the Quarantine sheet with the reason
`amount is required and must be a number` instead of killing the run.
Re-running on the same payload produces the same records and the same
`run_id` (a hash of the payload bytes).

## Output workbook

| Sheet | Contents |
|---|---|
| `Records` | One flattened row per unique `id`, sorted by `id`, formatted header, filters, frozen panes |
| `Quarantine` | Invalid records with index, id, validation reasons, and the raw JSON |
| `Audit_Log` | Run id, generation time (UTC), source, and the summary as JSON |

## How to run

```bash
pip install -r requirements.txt
python pipeline.py                                    # bundled sample payload
python pipeline.py --input path/to/payload.json       # your own file
python pipeline.py --url https://example.com/api/orders.json
python pipeline.py --output report.xlsx               # custom output path
```

The payload may be a bare JSON list or an object with a `records` list.
URL fetching uses only the standard library (`urllib`) — the single
third-party dependency is `openpyxl` for writing Excel.

## Validation rules

A record is quarantined (with every problem listed, not just the first) if:

- `id` is missing or not a non-empty string
- `customer.name` is missing, or `customer.email` lacks `@`
- `amount` is missing, not a number, or not greater than 0
- `currency` is not a 3-letter code
- `status` is not one of `pending`, `paid`, `shipped`, `cancelled`, `refunded`
- `updated_at` is missing or not an ISO 8601 timestamp

## Design principles

- **Quarantine, don't crash.** One malformed record should never block the
  other 10,000. Bad rows are isolated with reasons and raw JSON for review.
- **Latest wins, deterministically.** Deduplication keeps the record with
  the newest `updated_at` per `id`; output is sorted by `id`, so identical
  input always yields identical output.
- **Idempotent and auditable.** The run id is a hash of the payload, and
  every workbook carries its own audit log — you can always tell which
  input produced which report.
- **Stdlib-first.** No pandas, no HTTP library. One dependency
  (`openpyxl`) because writing formatted Excel is the one job the standard
  library cannot do.

## Tests

```bash
python -m unittest discover -s tests -v
```

6 tests covering the sample numbers, dedupe-keeps-latest, quarantine
reasons, flattening, idempotent re-runs with workbook structure, and
bare-list payloads.

## Project layout

```
pipeline.py                  CLI + ingestion, validation, dedupe, Excel writer
data/sample_payload.json     synthetic orders payload with planted anomalies
tests/test_pipeline.py       stdlib unittest suite
output/                      generated workbook (created by pipeline.py)
requirements.txt             openpyxl only
```

## Author

Ahmad Zaini Tholabi — Python Automation & Data Reconciliation
([github.com/zainitholabi](https://github.com/zainitholabi))
