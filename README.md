# Purchase Order ETL — Data Engineer Take-Home

A small Python pipeline that reads the two supplied semi-structured purchase-order layouts, validates every line item, writes one Excel workbook using the supplied 23-column template, and loads the rows into SQLite. It uses plain Python, regular expressions, `Decimal`, `sqlite3` and `openpyxl`. There is no ORM, pandas, orchestrator or data-quality framework.

**Result on the two samples:** 18 SKU rows (12 + 6), 3 rows flagged, 1 PO-level total mismatch, 0 failed files. Running the load three times leaves exactly 18 rows in SQLite.

## Project structure

```text
purchase-order-etl/
├── data/
│   ├── raw/                       # The two supplied TXT files
│   └── output/                    # Generated Excel workbook
├── logs/                          # Created when the pipeline runs
├── tests/
│   └── test_pipeline.py
├── database.py                    # SQLite schema and idempotent load
├── main.py                        # Entry point, Excel output, logging, exit code
├── parser.py                      # Layout detection and text parsing
├── validation.py                  # Numeric, consistency and duplicate checks
├── output_template_blank.xlsx     # Supplied template (never modified)
├── requirements.txt
├── run.sh
├── AGENTS.md
└── README.md
```

## Run it

Python 3.10+ is recommended.

```bash
python -m pip install -r requirements.txt
python main.py                      # processes every .txt in data/raw
python main.py path/to/po.txt       # or specific files
python -m unittest discover -s tests -v
```

Generated files:

- `data/output/purchase_orders_output.xlsx` — sheet `Purchase Orders` (the 23 template columns, in template order, 18 rows) and sheet `Validation Report` (one line per issue). The template's first sheet is renamed from `Sheet1`; its headers are untouched.
- `data/purchase_orders.db` — SQLite table `purchase_orders`.
- `logs/pipeline.log` — the audit trail (see "Logging and unattended runs").

## Approach

1. **Read as text.** Every value is kept as a string while parsing, so identifiers keep leading zeros (`0091120032129`) and malformed values (`55,440`) are not changed before anyone has judged them.
2. **Detect the layout** from the file's structure, not its name: the heading `DPT SKU/UPC` means Vendor A (tabular); the labels `PO NUMBER` plus `SKU:` mean Vendor B (key-value). Anything else fails with "Unsupported purchase-order layout".
3. **Parse** with one parser per layout. Both return the same structure: header, items, warnings.
4. **Validate** with `Decimal`. Printed values are never overwritten. Expected values and messages are stored beside them.
5. **Load SQLite** in one transaction per file.
6. **Write Excel** for all successfully parsed files into one workbook. `FILENAME` identifies the source of each row.
7. **Log and exit.** A summary line is logged and the exit code reflects failures.

## What the parser assumes (fixed vs flexible)

**Flexible**
- Header fields are found by label, not by position, so Vendor B's different order works unchanged.
- Ship To / Bill To are read as side-by-side columns split at the right-hand heading, and each is assigned by its **label**. Vendor A prints Ship To on the left and Vendor B prints Bill To on the left, and both work.
- Case differences and extra whitespace are tolerated.
- Unrecognised lines inside the item section are logged with their line number, not skipped silently.

**Fixed**
- Vendor A: one item per line with exactly 12 fields (dept, 8-digit SKU, part #, description, then 8 numbers), and the UPC on the next line.
- Vendor B: three lines per item (`SKU:` line, `DESC:` line, metrics line) with labelled values.
- Vendor A's buyer and ship terms are followed by two or more spaces; PO totals are printed with three decimals.
- US-style dates (`MM/DD/YY`). `06/11/26` is read as June 11. A DD/MM source would be ambiguous, and this should be confirmed with the business.

**What breaks with a third vendor tomorrow.** The detection rule, the item regex or label set and the address headings are all layout-specific, so a new format fails loudly as "Unsupported layout" (or as zero items parsed) rather than producing wrong data. The fix is a new `parse_vendor_x()` plus a detection rule. Validation, SQLite loading, Excel output and logging are reused unchanged.

## Field decisions and assumptions

| Field | Decision |
|---|---|
| **Total Cost** | Not defined in the brief. I used the **printed PO total** (Vendor A's `TOTALS` line, Vendor B's `EXT COST` total), repeated on every row of that PO. It is not a per-line total. |
| **Vendor** | The vendor name only. Vendor A's leading numeric code is dropped and the address is not included. Vendor B uses `VENDOR NAME`. |
| **Buyer, Ship To, Bill To** | Kept as printed, including leading codes such as `610` and `331`. Addresses are multi-line cells and keep any `PHONE` line. |
| **Dates** | Kept as printed text; format is validated, not converted. |
| **Identifiers** (SKU, UPC, vendor part #) | Written as text. Dept, CTNS, CSPK and EXT QTY are written as integers and other numeric fields as numbers. Values that are not valid numbers stay as text. |

## Messy-data decisions

Bad rows are retained and flagged. Nothing is dropped, invented or silently repaired.

| Case | Decision | Why |
|---|---|---|
| **SKU 71097218**: no UPC line | Keep the row, UPC blank/NULL, flag `Missing UPC` | The rest of the row is valid. A UPC cannot be derived safely, so it is not guessed. |
| **SKU 71293252**: printed EXT COST `4146.080`, expected `4046.080` | Keep the printed value, flag the mismatch with the expected value | I do not overwrite source data. The PO total below is evidence that the printed value is a typo. |
| **SKU 71293276**: COST printed as `55,440` | Keep the raw text `55,440` (text in Excel and SQLite), flag as invalid | Guessing `55.440` or `55440` would be silent data change. The evidence is strong, though: 55.440 × 116 = 6431.04, which equals the printed EXT COST. A reviewer can make that call using the flag. |
| **File-level problems** (unknown layout, no items, no PO number, unreadable file) | Fail that file, log the error, exit code 1; other files still run | Without a PO number a reliable key does not exist. |

**PO-level finding.** For Vendor A, the printed line EXT COSTs add up to **447,555.12**, but the printed PO total is **447,455.12**, a difference of exactly 100.00. Correcting SKU 71293252 to 4046.08 reconciles the file to the cent, which supports the typo reading. This is logged as a PO-level warning and appears once in the Validation Report. Vendor B reconciles exactly (33,040.20).

**Other checks per row**
- Required values: SKU, UPC, description.
- Every numeric field parses and none is negative.
- `EXT QTY = CTNS × CSPK`.
- `EXT COST = COST × expected EXT QTY`, rounded to three decimals.
- Duplicate SKU within one PO: every occurrence is flagged and all are kept.
- Header: vendor present, ship date present and a valid date format. Header issues are attached to each row of that PO.

## SQLite design and idempotency

- Table `purchase_orders` with primary key `(filename, po_number, source_line)`.
- For each input file, the loader **deletes that file's previous rows and inserts the latest rows in one transaction**. A failure rolls the whole file back. Re-running the same file cannot add duplicate rows, and if a file changes, stale rows from its older version are removed.
- **Why `source_line` and not SKU:** a SKU can legitimately appear twice in one PO. Keying on SKU would let the second line overwrite the first. The line number keeps both and also gives traceability back to the source.
- Raw printed values are stored as text. Expected quantity/cost, `is_valid` and the validation messages are stored beside them.

**Evidence:** I ran `python main.py` three times and `SELECT COUNT(*) FROM purchase_orders` returned 18 each time (12 from `purchase_order_sample.txt`, 6 from `purchase_order_sample_2.txt`). The test suite checks the same thing, plus that repeated SKU lines are not collapsed.

**Limitations**
- The replace is by **filename**. The same PO re-sent under a different filename would be loaded as a second set of rows. A production design would also key on the PO.
- One PO per file is assumed.

## Logging and unattended runs

`logs/pipeline.log` records, for every run: the file processed, rows parsed and flagged, each flagged row (source line, SKU, reason), unrecognised lines, PO-total comparison, Excel status and any exception. It ends with one summary line:

```
Run summary: files=2 processed=2 failed=0 rows=18 flagged=3 duplicate_rows=0
```

The console prints the same counts. Exit code is **1** if any file or the Excel step fails, otherwise **0**.

**How I would know overnight that something went wrong, without opening the output:**
- Alert on any **non-zero exit code** from the scheduler.
- Alert if the **`Run summary` line is missing** by a set time each morning. A job that never started leaves no error at all, and this is the failure that goes unnoticed.
- Alert (or send a digest) when the summary shows **`flagged > 0` or `failed > 0`**.

One honest gap: a run with data-quality flags still exits 0, so a scheduler watching only exit codes would show it as green. The summary line is what surfaces those.

## Tests

`python -m unittest discover -s tests -v` covers: both layouts parsing all 18 items; the three planted rows being retained and flagged; duplicate SKU detection on every occurrence; idempotent loading that keeps repeated SKU lines; the Excel sheet having the exact 23 template columns and 18 rows with `55,440` kept as text; the Validation Report contents including the PO-level warning; invalid ship dates being flagged; and a missing PO number not being loaded.

## What I would change or add with more time

- Move per-vendor anchors, labels and field patterns into config files, so onboarding a vendor is a config change rather than new parser code.
- Run it under an orchestrator (ADF or Airflow) with a quarantine folder for files that fail, and a real alert hook on the rules above.
- Add a run-history table in SQLite (file hash, time, counts) so reprocessing and drift are visible.
- Get more real vendor samples and add parser tests for layout variations.
- For high-volume vendors, use EDI (X12 850) rather than text parsing. For unknown layouts, consider an LLM or document-AI fallback, but with this deterministic validator still deciding what is accepted.
- Confirm with the business what `Total Cost` means and which date format each vendor uses.

## AI assistance

An AI coding assistant (Claude) was used. `AGENTS.md` is committed as-is and holds the instructions it was given: keep the code simple enough to explain live, standard library plus `openpyxl` only, read values as strings first, never guess or silently replace printed values, keep every row, and add a test with each behaviour change. I directed it by agreeing a plan first, then building piece by piece and checking the output against the source files rather than trusting its summaries.

**One thing the AI got wrong:** its first draft keyed the SQLite table on `(filename, po_number, sku)`. A SKU can repeat within a PO, so the second line would silently overwrite the first. I changed the key to `(filename, po_number, source_line)` and added a test that loads a repeated SKU and checks both rows survive.

A second, smaller one caught during planning: the assistant described the last **9** tokens of a Vendor A row as numeric. Checking against the file showed it is **8** (the ninth was the colour word in the description). The final parser uses an explicit pattern with 8 numeric groups.