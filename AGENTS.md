# Project Instructions

## 1. General Principles
- Keep the purchase-order ETL easy to read, maintain, and explain in a live walkthrough.
- Prefer simple, explicit Python code over clever abstractions.
- Avoid overengineering and unnecessary dependencies.
- Use Python standard library, `openpyxl`, SQLite, and `Decimal`.
- Do not introduce ORM, pandas, orchestration frameworks, async code, or data-quality frameworks.

## 2. Project Structure
- Keep the four main modules focused:
  - `parser.py`: Identify vendor formats and extract source values.
  - `validation.py`: Validate extracted values and document issues.
  - `database.py`: Handle SQLite schema, transactions, and idempotent loading.
  - `main.py`: Coordinate the ETL workflow and generate output.
- Keep responsibilities separate without creating unnecessary modules.

## 3. Parsing and Data Preservation
- Read source values as strings first.
- Never silently replace, discard, or modify printed source values.
- Never guess malformed values.
- Preserve every successfully identified line item, including invalid rows and repeated SKUs.
- Preserve source filename and original source line number.
- Handle vendor-specific layouts explicitly.
- Do not silently ignore unrecognized or malformed records.

## 4. Validation and Error Handling
For every detected issue, explicitly document one of these decisions:

- `SKIP_ROW`: Skip processing when a row cannot safely be used.
- `FLAG`: Retain the row and report the validation issue.
- `BEST_GUESS`: Only use a defensible correction and document the original value, corrected value, and reason.
- `FAIL_FILE`: Stop processing when the file cannot be safely interpreted.

Every decision must include a reason.

- Flag every occurrence of a duplicate SKU, including the first occurrence.
- Do not silently drop invalid or duplicate records.
- Use `Decimal` for monetary calculations.
- Keep original values available for auditing.

## 5. Excel Output
- Preserve the exact 23-column Excel template schema and column order.
- Do not rename, reorder, or add columns to the required output sheet.
- Include a separate validation report sheet.
- Make validation issues traceable to their source filename and line number.
- Verify the final workbook before reporting success.

## 6. Database
- Keep SQLite loading transactional and idempotent.
- Use `(filename, po_number, source_line)` as the unique line-item identity.
- Repeated SKU lines must never overwrite each other.
- Ensure failed transactions roll back cleanly.
- Make repeated runs safe without creating duplicate records.

## 7. Testing
- Use Python's built-in `unittest`.
- When changing behavior, add or update a focused test.
- Cover both vendor formats, malformed input, missing values, duplicate SKUs, numeric validation, database reruns, and Excel output.
- Do not claim tests passed unless they were actually executed.

## 8. Code Quality
- Add comments explaining decisions and non-obvious parsing behavior.
- Avoid comments that merely restate each line of code.
- Keep functions small and readable.
- Avoid unnecessary abstraction and duplicated logic.

## 9. Documentation
- Keep README instructions accurate and reproducible.
- Document assumptions, vendor formats, edge cases, validation decisions, and limitations.
- Disclose AI assistance honestly.
- Include setup, execution, output locations, and testing instructions.
- Never claim functionality that has not been implemented or tested.

## 10. Final Verification
Before considering the project complete:
- Run the complete test suite.
- Verify both vendor formats.
- Verify duplicate and invalid row handling.
- Verify transactional and idempotent database loading.
- Verify the exact 23-column Excel output.
- Verify validation report completeness.
- Ensure no records or validation issues disappear silently.