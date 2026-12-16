#!/usr/bin/env python3
"""Auto-fill UVSS Cheque Requisition Forms from a CSV of payees.

Reads a CSV containing payee name, email, and amount, and generates filled
UVSS Cheque Requisition Form PDFs (both individual files and a combined PDF)
by overlaying text onto the blank template PDF.
"""

from __future__ import annotations

import argparse
import csv
import io
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, replace
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Iterable, Sequence

from reportlab.pdfbase import pdfmetrics
from reportlab.pdfgen import canvas

PAGE_WIDTH = 612.0
PAGE_HEIGHT = 792.0

DEFAULT_TEMPLATE = Path(__file__).resolve().parent / "assets" / "ChequeReqForm2021.pdf"

# Default field values requested for Fall Honorarium runs
DEFAULT_VALUES = {
    "for_payment_of": "Fall Honorarium",
    "requested_by": "Donovan Wood-Gaines",
    "department": "UVSS Board",
    "requestor_email": "finance@uvss.ca",
    "date_requested": "2026-12-15",
    "account_name": "Honorarium",
    "account_code": "7215",
    "department_code": "530",
    "approved_by": "Donovan Wood-Gaines",
    "delivery": "",
    "pickup_by": "",
    "mail_address": "",
}

# Canonical field name -> accepted normalized CSV column headers (ordered by priority)
COLUMN_ALIASES: dict[str, tuple[str, ...]] = {
    "payee_name": (
        "name",
        "payee_name",
        "payee",
        "full_name",
        "recipient",
        "recipient_name",
        "payable_to",
        "issue_cheque_payable_to",
    ),
    "amount": (
        "total_amount",
        "total_amount_requested",
        "amount",
        "amount_charged",
        "total",
        "money",
        "payment",
        "payment_amount",
        "honorarium",
        "amount_cad",
        "dollars",
    ),
    # Optional columns
    "payee_email": (
        "email",
        "payee_email",
        "payees_email",
        "recipient_email",
        "email_address",
        "e_mail",
    ),
    "for_payment_of": ("for_payment_of", "payment_of", "description", "reason", "memo"),
    "requested_by": ("requested_by", "requestor", "requester"),
    "department": ("department", "of", "organization", "org", "board", "club"),
    "requestor_email": ("requestor_email", "requester_email", "requestors_email"),
    "date_requested": ("date_requested", "date"),
    "account_name": ("account_name", "name_of_account_charged", "account"),
    "account_code": ("account_code",),
    "department_code": ("department_code", "dept_code"),
    "approved_by": ("approved_by", "approver"),
    "delivery": ("delivery", "delivery_method", "delivery_option"),
    "pickup_by": ("pickup_by", "pick_up_by"),
    "mail_address": ("mail_address", "mailing_address", "address"),
}


@dataclass(frozen=True)
class FormDefaults:
    for_payment_of: str = DEFAULT_VALUES["for_payment_of"]
    requested_by: str = DEFAULT_VALUES["requested_by"]
    department: str = DEFAULT_VALUES["department"]
    requestor_email: str = DEFAULT_VALUES["requestor_email"]
    date_requested: str = DEFAULT_VALUES["date_requested"]
    account_name: str = DEFAULT_VALUES["account_name"]
    account_code: str = DEFAULT_VALUES["account_code"]
    department_code: str = DEFAULT_VALUES["department_code"]
    approved_by: str = DEFAULT_VALUES["approved_by"]
    delivery: str = DEFAULT_VALUES["delivery"]
    pickup_by: str = DEFAULT_VALUES["pickup_by"]
    mail_address: str = DEFAULT_VALUES["mail_address"]


@dataclass(frozen=True)
class ChequeRequest:
    row_number: int
    payee_name: str
    payee_email: str
    amount: Decimal
    for_payment_of: str
    requested_by: str
    department: str
    requestor_email: str
    date_requested: str
    account_name: str
    account_code: str
    department_code: str
    approved_by: str
    delivery: str = ""
    pickup_by: str = ""
    mail_address: str = ""

    @property
    def formatted_amount(self) -> str:
        quantized = self.amount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        return f"${quantized:,.2f}"

    def warnings(self) -> list[str]:
        notes: list[str] = []
        payee_norm = self.payee_name.strip().casefold()
        if payee_norm and payee_norm == self.requested_by.strip().casefold():
            notes.append(
                f"Row {self.row_number} ({self.payee_name}): payee matches 'Requested by' "
                f"('{self.requested_by}'). UVSS policy states the requestor cannot be the payee."
            )
        if payee_norm and payee_norm == self.approved_by.strip().casefold():
            notes.append(
                f"Row {self.row_number} ({self.payee_name}): payee matches 'Approved by' "
                f"('{self.approved_by}'). UVSS policy states you cannot approve a cheque payable to yourself."
            )
        return notes


def normalize_header(raw: str) -> str:
    cleaned = raw.strip().lstrip("\ufeff").lower()
    cleaned = cleaned.replace("'", "").replace("\u2019", "")
    cleaned = re.sub(r"[^a-z0-9]+", "_", cleaned)
    return cleaned.strip("_")


@dataclass(frozen=True)
class ParsedSheet:
    requests: list[ChequeRequest]
    notes: list[str]
    sheet_names: list[str]
    active_sheet: str | None = None

    def all_warnings(self) -> list[str]:
        return [*self.notes, *(w for r in self.requests for w in r.warnings())]


SUMMARY_ROW_NAMES = frozenset({"total", "totals", "grand total", "subtotal", "sum"})
EXCEL_NATIVE_EXTS = frozenset({".xlsx", ".xlsm"})
EXCEL_CONVERT_EXTS = frozenset({".xls", ".ods"})
SUPPORTED_SPREADSHEET_EXTS = frozenset({".csv", ".tsv", ".txt", ".xlsx", ".xlsm", ".xls", ".ods"})


def parse_amount(raw: str, row_number: int, allow_zero: bool = False) -> Decimal:
    cleaned = raw.strip()
    if not cleaned:
        raise ValueError(f"Row {row_number}: amount is empty.")
    cleaned = re.sub(r"(?i)\b(?:cad|usd)\b", "", cleaned)
    cleaned = cleaned.replace("$", "").replace(",", "").strip()
    if allow_zero and cleaned in ("-", "—", "–"):
        return Decimal("0.00")
    try:
        value = Decimal(cleaned)
    except InvalidOperation as exc:
        raise ValueError(f"Row {row_number}: invalid amount '{raw}'.") from exc
    if value < 0 or (value == 0 and not allow_zero):
        raise ValueError(f"Row {row_number}: amount must be positive (got '{raw}').")
    return value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def resolve_header_indices(headers: Sequence[str]) -> dict[str, int]:
    """Map canonical field names to the column index of the highest-priority matching header."""
    normalized_to_idx: dict[str, int] = {}
    for idx, raw_header in enumerate(headers):
        if raw_header is None:
            continue
        norm = normalize_header(str(raw_header))
        if norm and norm not in normalized_to_idx:
            normalized_to_idx[norm] = idx

    mapping: dict[str, int] = {}
    for canonical, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            if alias in normalized_to_idx:
                mapping[canonical] = normalized_to_idx[alias]
                break

    missing = [req for req in ("payee_name", "amount") if req not in mapping]
    if missing:
        labels = {"payee_name": "name", "amount": "total amount"}
        missing_str = ", ".join(labels[m] for m in missing)
        found = ", ".join(repr(h) for h in headers if h is not None and str(h).strip())
        raise ValueError(
            f"Spreadsheet is missing required column(s): {missing_str}. "
            f"Found headers: {found or '(none)'}. "
            f"Expected columns: name, total amount (optional: email)."
        )
    return mapping


def resolve_headers(fieldnames: Sequence[str]) -> dict[str, str]:
    """Map canonical field names to the highest-priority matching header string."""
    indices = resolve_header_indices(fieldnames)
    return {k: str(fieldnames[i]) for k, i in indices.items()}


def _local_tag(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _col_ref_to_index(cell_ref: str) -> int:
    letters = "".join(ch for ch in cell_ref if ch.isalpha()).upper()
    if not letters:
        return -1
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _extract_xml_text(elem: ET.Element) -> str:
    """Extract visible text from an OOXML <si> or <is> node, ignoring phonetic runs."""
    parts: list[str] = []
    for child in elem:
        tag = _local_tag(child.tag)
        if tag == "t" and child.text:
            parts.append(child.text)
        elif tag == "r":
            for sub in child:
                if _local_tag(sub.tag) == "t" and sub.text:
                    parts.append(sub.text)
    return "".join(parts)


def _normalize_zip_target(target: str) -> str:
    cleaned = target.replace("\\", "/").lstrip("/")
    if not cleaned.startswith("xl/"):
        cleaned = f"xl/{cleaned}"
    # Resolve any ".." segments safely
    parts: list[str] = []
    for seg in cleaned.split("/"):
        if seg == "..":
            if parts:
                parts.pop()
        elif seg and seg != ".":
            parts.append(seg)
    return "/".join(parts)


def read_xlsx_sheets(xlsx_bytes: bytes) -> dict[str, list[list[str]]]:
    """Read all worksheets from an .xlsx/.xlsm file using only Python stdlib."""
    try:
        zf = zipfile.ZipFile(io.BytesIO(xlsx_bytes))
    except zipfile.BadZipFile as exc:
        raise ValueError("Invalid Excel file: not a valid .xlsx/.xlsm archive.") from exc

    with zf:
        names_set = set(zf.namelist())

        # 1. Shared strings table (optional in minimal .xlsx files)
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in names_set:
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root:
                if _local_tag(si.tag) == "si":
                    shared_strings.append(_extract_xml_text(si))

        # 2. Resolve workbook sheet names -> XML paths
        sheet_entries: list[tuple[str, str]] = []
        if "xl/workbook.xml" in names_set:
            rels_map: dict[str, str] = {}
            if "xl/_rels/workbook.xml.rels" in names_set:
                rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
                for rel in rels_root:
                    if _local_tag(rel.tag) == "Relationship":
                        rid = rel.attrib.get("Id", "")
                        target = rel.attrib.get("Target", "")
                        if rid and target:
                            rels_map[rid] = _normalize_zip_target(target)

            wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
            for elem in wb_root.iter():
                if _local_tag(elem.tag) == "sheet":
                    name = elem.attrib.get("name", f"Sheet{len(sheet_entries) + 1}")
                    rid = ""
                    for attr_k, attr_v in elem.attrib.items():
                        if _local_tag(attr_k) == "id":
                            rid = attr_v
                            break
                    target = rels_map.get(rid)
                    if target and target in names_set:
                        sheet_entries.append((name, target))

        if not sheet_entries:
            # Fallback: discover worksheets directly
            ws_files = sorted(
                n for n in names_set if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")
            )
            for i, path in enumerate(ws_files, start=1):
                sheet_entries.append((f"Sheet{i}", path))

        if not sheet_entries:
            raise ValueError("No worksheets found in Excel file.")

        # 3. Parse each worksheet into rows of strings
        sheets: dict[str, list[list[str]]] = {}
        for sheet_name, sheet_path in sheet_entries:
            root = ET.fromstring(zf.read(sheet_path))
            sheet_data = None
            for elem in root:
                if _local_tag(elem.tag) == "sheetData":
                    sheet_data = elem
                    break
            if sheet_data is None:
                sheets[sheet_name] = []
                continue

            rows: list[list[str]] = []
            for row_elem in sheet_data:
                if _local_tag(row_elem.tag) != "row":
                    continue
                row_idx_attr = row_elem.attrib.get("r")
                if row_idx_attr and row_idx_attr.isdigit():
                    target_row_num = int(row_idx_attr)
                    while len(rows) + 1 < target_row_num:
                        rows.append([])

                cells: dict[int, str] = {}
                next_col = 0
                for c_elem in row_elem:
                    if _local_tag(c_elem.tag) != "c":
                        continue
                    ref = c_elem.attrib.get("r", "")
                    col_idx = _col_ref_to_index(ref) if ref else next_col
                    if col_idx < 0:
                        col_idx = next_col
                    next_col = col_idx + 1

                    cell_type = c_elem.attrib.get("t", "")
                    val = ""
                    if cell_type == "inlineStr":
                        for child in c_elem:
                            if _local_tag(child.tag) == "is":
                                val = _extract_xml_text(child)
                                break
                    else:
                        v_text = ""
                        for child in c_elem:
                            if _local_tag(child.tag) == "v" and child.text is not None:
                                v_text = child.text
                                break
                        if cell_type == "s":
                            if v_text.isdigit():
                                ss_idx = int(v_text)
                                if 0 <= ss_idx < len(shared_strings):
                                    val = shared_strings[ss_idx]
                        elif cell_type == "b":
                            val = "TRUE" if v_text == "1" else "FALSE"
                        elif cell_type == "e":
                            val = ""
                        else:
                            val = v_text

                    cells[col_idx] = val

                if cells:
                    max_col = max(cells)
                    rows.append([cells.get(i, "") for i in range(max_col + 1)])
                else:
                    rows.append([])
            sheets[sheet_name] = rows
        return sheets


def _read_xls_sheets_xlrd(raw_bytes: bytes) -> dict[str, list[list[str]]] | None:
    """Read legacy .xls files via xlrd if installed; return None if xlrd is unavailable."""
    try:
        import xlrd  # type: ignore[import-not-found]
    except ImportError:
        return None
    book = xlrd.open_workbook(file_contents=raw_bytes)
    sheets: dict[str, list[list[str]]] = {}
    for sheet in book.sheets():
        rows: list[list[str]] = []
        for r_idx in range(sheet.nrows):
            row_vals: list[str] = []
            for c_idx in range(sheet.ncols):
                cell = sheet.cell(r_idx, c_idx)
                if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK, xlrd.XL_CELL_ERROR):
                    row_vals.append("")
                elif cell.ctype == xlrd.XL_CELL_NUMBER:
                    num = cell.value
                    row_vals.append(str(int(num)) if num == int(num) else repr(num))
                elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    row_vals.append("TRUE" if cell.value else "FALSE")
                else:
                    row_vals.append(str(cell.value))
            rows.append(row_vals)
        sheets[sheet.name] = rows
    return sheets


def _convert_legacy_spreadsheet_to_xlsx(raw_bytes: bytes, suffix: str) -> bytes:
    """Convert legacy .xls or .ods to .xlsx using headless LibreOffice."""
    soffice = shutil.which("libreoffice") or shutil.which("soffice")
    if not soffice:
        raise ValueError(
            f"Cannot read '{suffix}' files in this environment. "
            f"Please save the spreadsheet as .xlsx or .csv and try again."
        )
    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp = Path(tmp_dir)
        profile_dir = tmp / "lo_profile"
        src = tmp / f"input{suffix}"
        src.write_bytes(raw_bytes)
        proc = subprocess.run(
            [
                soffice,
                "--headless",
                f"-env:UserInstallation={profile_dir.as_uri()}",
                "--convert-to",
                "xlsx",
                "--outdir",
                str(tmp),
                str(src),
            ],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            check=False,
        )
        converted = tmp / "input.xlsx"
        if proc.returncode != 0 or not converted.is_file():
            detail = proc.stderr.strip() or proc.stdout.strip() or f"exit code {proc.returncode}"
            raise RuntimeError(f"Failed to convert '{suffix}' file via LibreOffice: {detail}")
        return converted.read_bytes()


def parse_table_rows(
    rows: Sequence[Sequence[str]],
    defaults: FormDefaults | None = None,
    no_header: bool = False,
) -> tuple[list[ChequeRequest], list[str]]:
    defaults = defaults or FormDefaults()
    requests: list[ChequeRequest] = []
    notes: list[str] = []

    if no_header:
        for idx, row in enumerate(rows, start=1):
            if not row or all(not str(cell).strip() for cell in row):
                continue
            if len(row) < 2:
                raise ValueError(
                    f"Row {idx}: expected at least 2 columns (name, total amount), got {len(row)}."
                )
            payee_name = str(row[0]).strip()
            if len(row) == 2:
                payee_email = ""
                raw_amount = str(row[1]).strip()
            else:
                payee_email = str(row[1]).strip()
                raw_amount = str(row[2]).strip()
            if not payee_name:
                raise ValueError(f"Row {idx}: payee name is empty.")
            amount = parse_amount(raw_amount, idx)
            requests.append(
                ChequeRequest(
                    row_number=idx,
                    payee_name=payee_name,
                    payee_email=payee_email,
                    amount=amount,
                    for_payment_of=defaults.for_payment_of,
                    requested_by=defaults.requested_by,
                    department=defaults.department,
                    requestor_email=defaults.requestor_email,
                    date_requested=defaults.date_requested,
                    account_name=defaults.account_name,
                    account_code=defaults.account_code,
                    department_code=defaults.department_code,
                    approved_by=defaults.approved_by,
                    delivery=defaults.delivery,
                    pickup_by=defaults.pickup_by,
                    mail_address=defaults.mail_address,
                )
            )
    else:
        non_empty_indices = [
            i for i, r in enumerate(rows) if r and any(str(c).strip() for c in r)
        ]
        if not non_empty_indices:
            raise ValueError("Spreadsheet is empty or missing a header row.")

        # Scan up to the first 25 non-empty rows to handle Excel title banners above headers
        header_row_pos: int | None = None
        header_map: dict[str, int] | None = None
        for pos in non_empty_indices[:25]:
            try:
                header_map = resolve_header_indices([str(c) for c in rows[pos]])
                header_row_pos = pos
                break
            except ValueError:
                continue

        if header_map is None or header_row_pos is None:
            # Raise the helpful error against the first non-empty row
            resolve_header_indices([str(c) for c in rows[non_empty_indices[0]]])
            assert False  # unreachable

        def get_field(row: Sequence[str], key: str, fallback: str = "") -> str:
            col_idx = header_map.get(key)
            if col_idx is None or col_idx >= len(row):
                return fallback
            val = str(row[col_idx]).strip()
            return val if val else fallback

        data_entries = [
            (pos + 1, rows[pos])
            for pos in range(header_row_pos + 1, len(rows))
            if rows[pos] and any(str(c).strip() for c in rows[pos])
        ]

        for entry_i, (row_num, row) in enumerate(data_entries):
            payee_name = get_field(row, "payee_name")
            payee_email = get_field(row, "payee_email")
            raw_amount = get_field(row, "amount")

            if payee_name.casefold() in SUMMARY_ROW_NAMES:
                notes.append(f"Row {row_num}: skipped summary row ('{payee_name}').")
                continue

            if not payee_name:
                # Skip trailing Excel =SUM() rows that have no name
                remaining_named = any(
                    get_field(later_row, "payee_name")
                    and get_field(later_row, "payee_name").casefold() not in SUMMARY_ROW_NAMES
                    for _, later_row in data_entries[entry_i + 1 :]
                )
                if not remaining_named:
                    notes.append(f"Row {row_num}: skipped trailing summary row with no payee name.")
                    continue
                raise ValueError(f"Row {row_num}: payee name is empty.")

            amount = parse_amount(raw_amount, row_num, allow_zero=True)
            if amount == 0:
                notes.append(
                    f"Row {row_num} ({payee_name}): skipped because total amount is $0.00."
                )
                continue

            requests.append(
                ChequeRequest(
                    row_number=row_num,
                    payee_name=payee_name,
                    payee_email=payee_email,
                    amount=amount,
                    for_payment_of=get_field(row, "for_payment_of", defaults.for_payment_of),
                    requested_by=get_field(row, "requested_by", defaults.requested_by),
                    department=get_field(row, "department", defaults.department),
                    requestor_email=get_field(row, "requestor_email", defaults.requestor_email),
                    date_requested=get_field(row, "date_requested", defaults.date_requested),
                    account_name=get_field(row, "account_name", defaults.account_name),
                    account_code=get_field(row, "account_code", defaults.account_code),
                    department_code=get_field(row, "department_code", defaults.department_code),
                    approved_by=get_field(row, "approved_by", defaults.approved_by),
                    delivery=get_field(row, "delivery", defaults.delivery),
                    pickup_by=get_field(row, "pickup_by", defaults.pickup_by),
                    mail_address=get_field(row, "mail_address", defaults.mail_address),
                )
            )

    if not requests:
        raise ValueError("No payee rows found in spreadsheet.")
    return requests, notes


def parse_csv_text(
    csv_text: str,
    defaults: FormDefaults | None = None,
    no_header: bool = False,
    delimiter: str = ",",
) -> list[ChequeRequest]:
    stream = io.StringIO(csv_text.lstrip("\ufeff"))
    rows = list(csv.reader(stream, delimiter=delimiter))
    requests, _ = parse_table_rows(rows, defaults=defaults, no_header=no_header)
    return requests


def parse_spreadsheet_bytes(
    data: bytes,
    filename: str = "upload.csv",
    defaults: FormDefaults | None = None,
    no_header: bool = False,
    sheet_name: str | None = None,
) -> ParsedSheet:
    suffix = Path(filename).suffix.lower()
    if suffix in EXCEL_NATIVE_EXTS or suffix in EXCEL_CONVERT_EXTS:
        sheets: dict[str, list[list[str]]] | None = None
        if suffix == ".xls":
            sheets = _read_xls_sheets_xlrd(data)
        if sheets is None:
            xlsx_bytes = (
                data
                if suffix in EXCEL_NATIVE_EXTS
                else _convert_legacy_spreadsheet_to_xlsx(data, suffix)
            )
            sheets = read_xlsx_sheets(xlsx_bytes)
        sheet_names = list(sheets.keys())

        selected: str | None = None
        if sheet_name:
            if sheet_name in sheets:
                selected = sheet_name
            elif sheet_name.isdigit() and 1 <= int(sheet_name) <= len(sheet_names):
                selected = sheet_names[int(sheet_name) - 1]
            else:
                raise ValueError(
                    f"Worksheet '{sheet_name}' not found. Available sheets: {', '.join(sheet_names)}."
                )
            requests, notes = parse_table_rows(
                sheets[selected], defaults=defaults, no_header=no_header
            )
            return ParsedSheet(
                requests=requests, notes=notes, sheet_names=sheet_names, active_sheet=selected
            )

        # Auto-select the first sheet that contains the expected columns; otherwise show first sheet error
        first_error: ValueError | None = None
        for name in sheet_names:
            try:
                requests, notes = parse_table_rows(
                    sheets[name], defaults=defaults, no_header=no_header
                )
                return ParsedSheet(
                    requests=requests, notes=notes, sheet_names=sheet_names, active_sheet=name
                )
            except ValueError as exc:
                if first_error is None:
                    first_error = exc
        assert first_error is not None
        raise first_error

    if suffix in ("", ".csv", ".tsv", ".txt"):
        text = data.decode("utf-8-sig")
        delimiter = "\t" if suffix == ".tsv" else ","
        rows = list(csv.reader(io.StringIO(text), delimiter=delimiter))
        requests, notes = parse_table_rows(rows, defaults=defaults, no_header=no_header)
        return ParsedSheet(requests=requests, notes=notes, sheet_names=[], active_sheet=None)

    raise ValueError(
        f"Unsupported file type '{suffix}'. Supported formats: .xlsx, .xlsm, .xls, .ods, .csv, .tsv."
    )


def parse_input_file(
    input_path: Path,
    defaults: FormDefaults | None = None,
    no_header: bool = False,
    sheet_name: str | None = None,
) -> ParsedSheet:
    return parse_spreadsheet_bytes(
        input_path.read_bytes(),
        filename=input_path.name,
        defaults=defaults,
        no_header=no_header,
        sheet_name=sheet_name,
    )


def parse_csv_file(
    csv_path: Path,
    defaults: FormDefaults | None = None,
    no_header: bool = False,
) -> list[ChequeRequest]:
    return parse_input_file(csv_path, defaults=defaults, no_header=no_header).requests


def _fit_font_size(
    text: str,
    font_name: str,
    max_width: float,
    preferred_size: float = 10.5,
    min_size: float = 7.0,
) -> float:
    size = preferred_size
    while size > min_size:
        if pdfmetrics.stringWidth(text, font_name, size) <= max_width:
            return size
        size -= 0.5
    return min_size


def _draw_fitted_text(
    c: canvas.Canvas,
    text: str,
    x: float,
    y: float,
    max_width: float,
    font_name: str = "Helvetica",
    font_size: float = 10.5,
    align: str = "left",
) -> None:
    if not text:
        return
    size = _fit_font_size(text, font_name, max_width, preferred_size=font_size)
    c.setFont(font_name, size)
    if align == "center":
        c.drawCentredString(x, y, text)
    elif align == "right":
        c.drawRightString(x, y, text)
    else:
        c.drawString(x, y, text)


def _draw_checkmark(c: canvas.Canvas, x: float, y: float, size: float = 10.0) -> None:
    """Draw a crisp X inside a checkbox located at bottom-left (x, y)."""
    pad = 2.0
    c.saveState()
    c.setLineWidth(1.2)
    c.setStrokeColorRGB(0.05, 0.05, 0.05)
    c.line(x + pad, y + pad, x + size - pad, y + size - pad)
    c.line(x + pad, y + size - pad, x + size - pad, y + pad)
    c.restoreState()


def build_overlay_pdf(req: ChequeRequest, overlay_path: Path) -> None:
    """Generate a single-page transparent PDF overlay matching ChequeReqForm2021.pdf."""
    c = canvas.Canvas(str(overlay_path), pagesize=(PAGE_WIDTH, PAGE_HEIGHT))
    c.setFillColorRGB(0.05, 0.05, 0.08)

    # --- Section 1: General Information ---
    # Issue cheque payable to: line x=[172.82, 562.05], y=654.94
    _draw_fitted_text(c, req.payee_name, x=176.0, y=657.8, max_width=382.0, font_size=10.5)

    # Payee's email: text underline x=[126.6, 560.1], underline sits at ~628.6
    _draw_fitted_text(c, req.payee_email, x=130.0, y=632.0, max_width=426.0, font_size=10.5)

    # For payment of: line x=[131.66, 562.41], y=603.82
    _draw_fitted_text(c, req.for_payment_of, x=135.0, y=606.8, max_width=424.0, font_size=10.5)

    # Requested by: line x=[130.94, 319.24], y=572.26
    _draw_fitted_text(c, req.requested_by, x=134.0, y=575.6, max_width=182.0, font_size=10.5)

    # of: line x=[330.43, 561.09], y=572.26
    _draw_fitted_text(c, req.department, x=334.0, y=575.6, max_width=224.0, font_size=10.5)

    # Requestor's email: line x=[144.38, 330.67], y=541.78
    _draw_fitted_text(c, req.requestor_email, x=148.0, y=544.8, max_width=180.0, font_size=10.5)

    # Date requested: line x=[407.35, 579.69], y=541.78
    _draw_fitted_text(c, req.date_requested, x=411.0, y=544.8, max_width=165.0, font_size=10.5)

    # --- Section 2: Delivery Information (optional) ---
    delivery_norm = re.sub(r"[^a-z]+", "_", req.delivery.strip().lower()).strip("_")
    if delivery_norm in ("pickup", "pick_up", "pickup_payee", "pick_up_by_payee", "payee"):
        _draw_checkmark(c, x=60.00, y=495.67, size=10.45)
    elif delivery_norm in ("pickup_other", "pick_up_other", "other", "pick_up_by"):
        _draw_checkmark(c, x=60.00, y=474.55, size=9.96)
        if req.pickup_by:
            _draw_fitted_text(c, req.pickup_by, x=118.0, y=476.6, max_width=124.0, font_size=9.5)
    elif delivery_norm in ("mail", "mailed"):
        _draw_checkmark(c, x=276.05, y=495.79, size=9.96)
        if req.mail_address:
            # Support up to 3 lines separated by newline, semicolon, or pipe
            lines = [
                part.strip()
                for part in re.split(r"[\n;|]+", req.mail_address)
                if part.strip()
            ][:3]
            mail_ys = (476.4, 456.2, 436.1)
            for line_text, y_pos in zip(lines, mail_ys):
                _draw_fitted_text(c, line_text, x=278.0, y=y_pos, max_width=246.0, font_size=9.5)

    # --- Section 3: Payment Information ---
    # Row 1 cells: y=[359.57, 373.39], baseline=363.2
    row1_y = 363.2
    # Col 1: Name of Account Charged x=[38.88, 285.89]
    _draw_fitted_text(c, req.account_name, x=44.0, y=row1_y, max_width=237.0, font_size=10.0)
    # Col 2: Account Code x=[286.97, 376.03] -> center 331.5
    _draw_fitted_text(
        c, req.account_code, x=331.5, y=row1_y, max_width=82.0, font_size=10.0, align="center"
    )
    # Col 3: Department Code x=[376.99, 468.09] -> center 422.5
    _draw_fitted_text(
        c, req.department_code, x=422.5, y=row1_y, max_width=84.0, font_size=10.0, align="center"
    )
    # Col 4: $ Amount Charged x=[469.18, 564.34] -> right-aligned at 558.0
    _draw_fitted_text(
        c, req.formatted_amount, x=558.0, y=row1_y, max_width=86.0, font_size=10.0, align="right"
    )

    # Total amount requested cell: y=[253.49, 267.29], x=[469.18, 564.34]
    _draw_fitted_text(
        c,
        req.formatted_amount,
        x=558.0,
        y=257.1,
        max_width=86.0,
        font_name="Helvetica-Bold",
        font_size=10.0,
        align="right",
    )

    # --- Section 4: Approval ---
    # (1) Approved by: line x=[105.14, 274.96], y=185.78 (thickness 1.08 -> top 186.86)
    _draw_fitted_text(c, req.approved_by, x=109.0, y=189.6, max_width=162.0, font_size=10.5)

    c.showPage()
    c.save()


def _run_qpdf(args: list[str]) -> None:
    """Run qpdf; exit code 0 (ok) and 3 (ok with warnings) are treated as success."""
    proc = subprocess.run(
        ["qpdf", *args],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        check=False,
    )
    if proc.returncode not in (0, 3):
        raise RuntimeError(
            f"qpdf failed (exit {proc.returncode}): {proc.stderr.strip() or proc.stdout.strip()}"
        )


def render_filled_pdf(req: ChequeRequest, template_pdf: Path, output_pdf: Path) -> None:
    output_pdf.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
        overlay_path = Path(tmp.name)
    try:
        build_overlay_pdf(req, overlay_path)
        _run_qpdf([str(template_pdf), "--overlay", str(overlay_path), "--", str(output_pdf)])
    finally:
        overlay_path.unlink(missing_ok=True)


def combine_pdfs(input_pdfs: Sequence[Path], combined_pdf: Path) -> None:
    if not input_pdfs:
        raise ValueError("No PDFs to combine.")
    combined_pdf.parent.mkdir(parents=True, exist_ok=True)
    _run_qpdf(["--empty", "--pages", *[str(p) for p in input_pdfs], "--", str(combined_pdf)])


def safe_filename_slug(name: str) -> str:
    slug = re.sub(r"[^A-Za-z0-9]+", "_", name.strip()).strip("_")
    return slug or "payee"


def generate_batch(
    requests: Sequence[ChequeRequest],
    output_dir: Path,
    template_pdf: Path = DEFAULT_TEMPLATE,
    write_individual: bool = True,
    combined_filename: str | None = "all_cheque_reqs.pdf",
) -> tuple[list[Path], Path | None]:
    if not template_pdf.is_file():
        raise FileNotFoundError(f"Template PDF not found: {template_pdf}")

    output_dir.mkdir(parents=True, exist_ok=True)
    individual_paths: list[Path] = []

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_root = Path(tmp_dir)
        width = max(2, len(str(len(requests))))
        for idx, req in enumerate(requests, start=1):
            filename = f"ChequeReq_{idx:0{width}d}_{safe_filename_slug(req.payee_name)}.pdf"
            target = (output_dir / filename) if write_individual else (tmp_root / filename)
            render_filled_pdf(req, template_pdf, target)
            individual_paths.append(target)

        combined_path: Path | None = None
        if combined_filename:
            combined_path = output_dir / combined_filename
            combine_pdfs(individual_paths, combined_path)

    return (individual_paths if write_individual else []), combined_path


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Auto-fill UVSS Cheque Requisition Form PDFs from an Excel or CSV file.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument(
        "input_file",
        type=Path,
        help="Input Excel (.xlsx, .xlsm, .xls, .ods) or CSV file with 'name' and 'total amount' columns (optional: 'email').",
    )
    parser.add_argument(
        "-o",
        "--output-dir",
        type=Path,
        default=Path("output"),
        help="Directory to write generated PDFs.",
    )
    parser.add_argument(
        "--sheet",
        default=None,
        help="Excel worksheet name or 1-based sheet index (auto-detects matching sheet by default).",
    )
    parser.add_argument(
        "--template",
        type=Path,
        default=DEFAULT_TEMPLATE,
        help="Path to blank ChequeReqForm2021.pdf template.",
    )
    parser.add_argument(
        "--combined-name",
        default="all_cheque_reqs.pdf",
        help="Filename for the combined multi-page PDF inside --output-dir.",
    )
    parser.add_argument(
        "--no-combined",
        action="store_true",
        help="Skip creating a combined multi-page PDF.",
    )
    parser.add_argument(
        "--combined-only",
        action="store_true",
        help="Only output the combined multi-page PDF (no individual per-payee PDFs).",
    )
    parser.add_argument(
        "--no-header",
        action="store_true",
        help="Treat the spreadsheet as having no header row (2 cols: name, total amount; or 3 cols: name, email, total amount).",
    )

    defaults_group = parser.add_argument_group("Default Form Fields")
    defaults_group.add_argument("--for-payment-of", default=DEFAULT_VALUES["for_payment_of"])
    defaults_group.add_argument("--requested-by", default=DEFAULT_VALUES["requested_by"])
    defaults_group.add_argument("--department", default=DEFAULT_VALUES["department"])
    defaults_group.add_argument("--requestor-email", default=DEFAULT_VALUES["requestor_email"])
    defaults_group.add_argument("--date", dest="date_requested", default=DEFAULT_VALUES["date_requested"])
    defaults_group.add_argument("--account-name", default=DEFAULT_VALUES["account_name"])
    defaults_group.add_argument("--account-code", default=DEFAULT_VALUES["account_code"])
    defaults_group.add_argument("--department-code", default=DEFAULT_VALUES["department_code"])
    defaults_group.add_argument("--approved-by", default=DEFAULT_VALUES["approved_by"])
    defaults_group.add_argument(
        "--delivery",
        choices=("", "pickup", "pickup_other", "mail"),
        default=DEFAULT_VALUES["delivery"],
        help="Optional delivery checkbox to mark.",
    )
    defaults_group.add_argument("--pickup-by", default=DEFAULT_VALUES["pickup_by"])
    defaults_group.add_argument("--mail-address", default=DEFAULT_VALUES["mail_address"])

    return parser


def main(argv: Iterable[str] | None = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(list(argv) if argv is not None else None)

    if args.no_combined and args.combined_only:
        parser.error("Cannot use --no-combined and --combined-only together.")

    defaults = FormDefaults(
        for_payment_of=args.for_payment_of,
        requested_by=args.requested_by,
        department=args.department,
        requestor_email=args.requestor_email,
        date_requested=args.date_requested,
        account_name=args.account_name,
        account_code=args.account_code,
        department_code=args.department_code,
        approved_by=args.approved_by,
        delivery=args.delivery,
        pickup_by=args.pickup_by,
        mail_address=args.mail_address,
    )

    try:
        parsed = parse_input_file(
            args.input_file,
            defaults=defaults,
            no_header=args.no_header,
            sheet_name=args.sheet,
        )
    except (OSError, ValueError, RuntimeError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    requests = parsed.requests
    for warning in parsed.all_warnings():
        print(f"Warning: {warning}", file=sys.stderr)

    combined_name = None if args.no_combined else args.combined_name
    try:
        individual_paths, combined_path = generate_batch(
            requests=requests,
            output_dir=args.output_dir,
            template_pdf=args.template,
            write_individual=not args.combined_only,
            combined_filename=combined_name,
        )
    except (OSError, ValueError, RuntimeError) as exc:
        print(f"Error generating PDFs: {exc}", file=sys.stderr)
        return 1

    total_amount = sum((r.amount for r in requests), Decimal("0.00"))
    sheet_info = f" (sheet '{parsed.active_sheet}')" if parsed.active_sheet else ""
    print(
        f"Generated {len(requests)} cheque requisition form(s){sheet_info} "
        f"totaling ${total_amount:,.2f}:"
    )
    for p in individual_paths:
        print(f"  - {p}")
    if combined_path:
        print(f"  - Combined PDF: {combined_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
