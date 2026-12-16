<img src="assets/icon.svg" width="64" height="64" alt="">

# chequeReqHelper

Auto-fills the UVSS Cheque Requisition Form ([`assets/ChequeReqForm2021.pdf`](assets/ChequeReqForm2021.pdf)) in bulk from an **Excel** (`.xlsx`, `.xlsm`, `.xls`, `.ods`) or **CSV** file containing `name` and `total amount` columns (with optional `email`).

## Pre-configured Defaults

| Form Field | Default Value |
|---|---|
| **For payment of** | `Fall Honorarium` |
| **Requested by** | `Donovan Wood-Gaines` |
| **of** | `UVSS Board` |
| **Requestor's email** | `finance@uvss.ca` |
| **Date requested** | `2026-12-15` |
| **Name of Account Charged** | `Honorarium` |
| **Account Code** | `7215` |
| **Department Code** | `530` |
| **(1) Approved by** | `Donovan Wood-Gaines` |

Both the `$ Amount Charged` row and the `Total amount requested` row are populated automatically from each row's `total amount`.

## Web App (GitHub Pages)

Hosted statically at **`https://donovan.matthewcurtis.dev`** via [index.html](index.html) and [assets/app.js](assets/app.js). All Excel/CSV parsing and PDF generation runs 100% locally in your browser — spreadsheets never leave your device.

To run the static web app locally:
```bash
python3 -m http.server 8765
```
(Or run `python3 web.py` for the Python-backed local server.)

## Quick Start (CLI)

```bash
python3 fill_cheque_reqs.py honorariums.xlsx -o output
# or with CSV:
python3 fill_cheque_reqs.py sample_payees.csv -o output
```

This writes:
- Individual PDFs per payee (`output/ChequeReq_01_<Name>.pdf`, ...)
- A combined multi-page PDF (`output/all_cheque_reqs.pdf`)

### Useful CLI Options

```bash
# Pick a specific Excel worksheet by name or 1-based index
python3 fill_cheque_reqs.py honorariums.xlsx --sheet "Fall 2026" -o output

# Override any default field
python3 fill_cheque_reqs.py honorariums.xlsx -o output \
  --for-payment-of "Spring Honorarium" \
  --date 2027-04-15 \
  --delivery pickup

# Only output the combined multi-page PDF
python3 fill_cheque_reqs.py honorariums.xlsx -o output --combined-only

# Headerless spreadsheet (2 columns: name, total amount; or 3 columns: name, email, total amount)
python3 fill_cheque_reqs.py payees.csv -o output --no-header
```

Run `python3 fill_cheque_reqs.py --help` to see all options.

## Spreadsheet Format

Supported file types: `.xlsx`, `.xlsm` (parsed natively with Python stdlib), `.xls`, `.ods` (via LibreOffice), and `.csv` / `.tsv`.

Required columns (matched case-insensitively, even if there are title/blank rows above the header row):
- **`name`** (also accepts `payee_name`, `payee`, `full_name`, `recipient`, `payable_to`)
- **`total amount`** (also accepts `total_amount`, `amount`, `amount_charged`, `total`, `money`, `payment`, `honorarium`; accepts `250`, `$250.00`, `1,250.5`, etc.)

Optional columns:
- **`email`** (populates `Payee's email:` if present; left blank if omitted)
- Per-row overrides: `for_payment_of`, `requested_by`, `department`, `requestor_email`, `date_requested`, `account_name`, `account_code`, `department_code`, `approved_by`, `delivery`, `pickup_by`, `mail_address`.

Summary rows (e.g. `Total` / `Grand Total` or trailing `=SUM(...)` rows with no name) and `$0.00` rows are automatically skipped with a notice.

## Requirements

- Python 3 + `reportlab`
- `qpdf`
