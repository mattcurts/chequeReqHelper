"""Tests for fill_cheque_reqs.py and web.py."""

from __future__ import annotations

import base64
import io
import json
import subprocess
import tempfile
import threading
import unittest
import urllib.request
import zipfile
from decimal import Decimal
from http.server import ThreadingHTTPServer
from pathlib import Path

from fill_cheque_reqs import (
    DEFAULT_TEMPLATE,
    FormDefaults,
    generate_batch,
    main as cli_main,
    parse_csv_text,
    parse_spreadsheet_bytes,
)
from web import ChequeReqHandler


class ParseCsvTests(unittest.TestCase):
    def test_parses_two_column_name_and_total_amount(self) -> None:
        csv_text = 'Name,Total Amount\nJordan Patel,"$1,250.5"\n\nSam Lee,75 CAD\n'
        reqs = parse_csv_text(csv_text)
        self.assertEqual(len(reqs), 2)

        first = reqs[0]
        self.assertEqual(first.payee_name, "Jordan Patel")
        self.assertEqual(first.payee_email, "")
        self.assertEqual(first.amount, Decimal("1250.50"))
        self.assertEqual(first.formatted_amount, "$1,250.50")
        self.assertEqual(first.for_payment_of, "Fall Honorarium")
        self.assertEqual(first.requested_by, "Donovan Wood-Gaines")
        self.assertEqual(first.department, "UVSS Board")
        self.assertEqual(first.requestor_email, "finance@uvss.ca")
        self.assertEqual(first.date_requested, "2026-12-15")
        self.assertEqual(first.account_name, "Honorarium")
        self.assertEqual(first.account_code, "7215")
        self.assertEqual(first.department_code, "530")
        self.assertEqual(first.approved_by, "Donovan Wood-Gaines")
        self.assertEqual(reqs[1].formatted_amount, "$75.00")

    def test_prefers_total_amount_over_other_amount_columns(self) -> None:
        csv_text = "name,amount,total amount\nJane Doe,50,200\n"
        reqs = parse_csv_text(csv_text)
        self.assertEqual(reqs[0].formatted_amount, "$200.00")

    def test_parses_optional_email_and_flexible_headers(self) -> None:
        csv_text = '\ufeffPayee Name,Payee\'s Email,Amount\nJane Doe,jane@uvic.ca,"$1,250.5"\n'
        reqs = parse_csv_text(csv_text)
        self.assertEqual(reqs[0].payee_name, "Jane Doe")
        self.assertEqual(reqs[0].payee_email, "jane@uvic.ca")
        self.assertEqual(reqs[0].formatted_amount, "$1,250.50")

    def test_no_header_mode_two_and_three_columns(self) -> None:
        reqs2 = parse_csv_text("Taylor Kim,300\n", no_header=True)
        self.assertEqual(len(reqs2), 1)
        self.assertEqual(reqs2[0].payee_name, "Taylor Kim")
        self.assertEqual(reqs2[0].payee_email, "")
        self.assertEqual(reqs2[0].formatted_amount, "$300.00")

        reqs3 = parse_csv_text("Taylor Kim,tkim@uvic.ca,300\n", no_header=True)
        self.assertEqual(reqs3[0].payee_email, "tkim@uvic.ca")
        self.assertEqual(reqs3[0].formatted_amount, "$300.00")

    def test_per_row_override_columns(self) -> None:
        csv_text = "name,total amount,for_payment_of,account_code\nChris Ng,100,Winter Honorarium,7220\n"
        reqs = parse_csv_text(csv_text)
        self.assertEqual(reqs[0].for_payment_of, "Winter Honorarium")
        self.assertEqual(reqs[0].account_code, "7220")
        self.assertEqual(reqs[0].department_code, "530")

    def test_self_approval_warning(self) -> None:
        csv_text = "name,total amount\nDonovan Wood-Gaines,150\n"
        reqs = parse_csv_text(csv_text)
        warnings = reqs[0].warnings()
        self.assertEqual(len(warnings), 2)
        self.assertIn("Requested by", warnings[0])
        self.assertIn("Approved by", warnings[1])

    def test_validation_errors(self) -> None:
        with self.assertRaises(ValueError):
            parse_csv_text("name,notes\nJane,hello\n")
        with self.assertRaises(ValueError):
            parse_csv_text("name,total amount\nJane,-10\n")
        with self.assertRaises(ValueError):
            parse_csv_text("name,total amount\nJane,abc\n")


class PdfGenerationTests(unittest.TestCase):
    def test_end_to_end_pdf_generation_and_text_content(self) -> None:
        csv_text = (
            "payee_name,email,amount\n"
            "Jordan Patel,jordan.patel@uvic.ca,250.00\n"
            "Maya Chen,maya.chen@uvic.ca,$175.50\n"
        )
        reqs = parse_csv_text(csv_text)
        with tempfile.TemporaryDirectory() as tmp_dir:
            out_dir = Path(tmp_dir)
            individuals, combined = generate_batch(reqs, out_dir, template_pdf=DEFAULT_TEMPLATE)
            self.assertEqual(len(individuals), 2)
            self.assertIsNotNone(combined)
            assert combined is not None
            self.assertTrue(combined.is_file())

            # Verify combined PDF has 2 pages
            npages = subprocess.check_output(["qpdf", "--show-npages", str(combined)], text=True).strip()
            self.assertEqual(npages, "2")

            # Verify all filled fields appear in extracted text of first form
            extracted = subprocess.check_output(["pdftotext", str(individuals[0]), "-"], text=True)
            for expected in (
                "Jordan Patel",
                "jordan.patel@uvic.ca",
                "Fall Honorarium",
                "Donovan Wood-Gaines",
                "UVSS Board",
                "finance@uvss.ca",
                "2026-12-15",
                "Honorarium",
                "7215",
                "530",
                "$250.00",
            ):
                self.assertIn(expected, extracted)

    def test_cli_entrypoint(self) -> None:
        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp = Path(tmp_dir)
            csv_file = tmp / "payees.csv"
            csv_file.write_text("name,email,amount\nAlex Rivera,alex@uvic.ca,400\n", encoding="utf-8")
            out_dir = tmp / "out"
            rc = cli_main([str(csv_file), "-o", str(out_dir)])
            self.assertEqual(rc, 0)
            self.assertTrue((out_dir / "ChequeReq_01_Alex_Rivera.pdf").is_file())
            self.assertTrue((out_dir / "all_cheque_reqs.pdf").is_file())


class WebUiTests(unittest.TestCase):
    def setUp(self) -> None:
        ChequeReqHandler.template_pdf = DEFAULT_TEMPLATE
        self.server = ThreadingHTTPServer(("127.0.0.1", 0), ChequeReqHandler)
        self.port = self.server.server_address[1]
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()

    def tearDown(self) -> None:
        self.server.shutdown()
        self.server.server_close()

    def _post_json(self, path: str, payload: dict) -> tuple[int, bytes, str]:
        req = urllib.request.Request(
            f"http://127.0.0.1:{self.port}{path}",
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req) as resp:
            return resp.status, resp.read(), resp.headers.get("Content-Type", "")

    def test_preview_and_generate_endpoints(self) -> None:
        csv_text = "name,email,amount\nJordan Patel,jordan@uvic.ca,250\nMaya Chen,maya@uvic.ca,100\n"
        status, body, ctype = self._post_json("/api/preview", {"csv_text": csv_text})
        self.assertEqual(status, 200)
        self.assertIn("application/json", ctype)
        data = json.loads(body.decode("utf-8"))
        self.assertEqual(len(data["rows"]), 2)
        self.assertEqual(data["total_formatted"], "$350.00")

        status, pdf_bytes, ctype = self._post_json(
            "/api/generate", {"csv_text": csv_text, "mode": "combined"}
        )
        self.assertEqual(status, 200)
        self.assertIn("application/pdf", ctype)
        self.assertTrue(pdf_bytes.startswith(b"%PDF-"))

        status, zip_bytes, ctype = self._post_json(
            "/api/generate", {"csv_text": csv_text, "mode": "zip"}
        )
        self.assertEqual(status, 200)
        self.assertIn("application/zip", ctype)
        with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
            names = sorted(zf.namelist())
            self.assertEqual(
                names,
                [
                    "ChequeReq_01_Jordan_Patel.pdf",
                    "ChequeReq_02_Maya_Chen.pdf",
                    "all_cheque_reqs.pdf",
                ],
            )

    def test_excel_upload_preview_and_generate(self) -> None:
        xlsx_bytes = _make_sample_xlsx()
        b64 = base64.b64encode(xlsx_bytes).decode("ascii")
        status, body, _ = self._post_json(
            "/api/preview",
            {"file_name": "honorariums.xlsx", "file_b64": b64},
        )
        self.assertEqual(status, 200)
        data = json.loads(body.decode("utf-8"))
        self.assertEqual(data["sheet_names"], ["Notes", "Fall Honorariums"])
        self.assertEqual(data["active_sheet"], "Fall Honorariums")
        self.assertEqual(len(data["rows"]), 2)
        self.assertEqual(data["total_formatted"], "$425.50")
        self.assertTrue(any("skipped" in w.lower() for w in data["warnings"]))

        status, pdf_bytes, ctype = self._post_json(
            "/api/generate",
            {
                "file_name": "honorariums.xlsx",
                "file_b64": b64,
                "sheet_name": "Fall Honorariums",
                "mode": "combined",
            },
        )
        self.assertEqual(status, 200)
        self.assertIn("application/pdf", ctype)
        self.assertTrue(pdf_bytes.startswith(b"%PDF-"))


def _make_sample_xlsx() -> bytes:
    """Build a minimal valid multi-sheet .xlsx workbook using Python stdlib."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "xl/workbook.xml",
            """<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Notes" sheetId="1" r:id="rId1"/>
    <sheet name="Fall Honorariums" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>""",
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>""",
        )
        zf.writestr(
            "xl/sharedStrings.xml",
            """<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="7" uniqueCount="7">
  <si><t>UVSS Fall 2026 Honorarium Tracker</t></si>
  <si><t>Name</t></si>
  <si><t>Total Amount</t></si>
  <si><t>Jordan Patel</t></si>
  <si><t>Maya Chen</t></si>
  <si><t>Zero Person</t></si>
  <si><t>Total</t></si>
</sst>""",
        )
        # Sheet 1: Notes tab (no matching headers)
        zf.writestr(
            "xl/worksheets/sheet1.xml",
            """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>Internal notes only</t></is></c></row>
  </sheetData>
</worksheet>""",
        )
        # Sheet 2: Title banner in row 1, blank row 2, headers in row 3, data + $0 row + Total row
        zf.writestr(
            "xl/worksheets/sheet2.xml",
            """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c></row>
    <row r="3">
      <c r="A3" t="s"><v>1</v></c>
      <c r="C3" t="s"><v>2</v></c>
    </row>
    <row r="4">
      <c r="A4" t="s"><v>3</v></c>
      <c r="C4"><v>250.00000000000003</v></c>
    </row>
    <row r="5">
      <c r="A5" t="s"><v>4</v></c>
      <c r="C5"><v>175.5</v></c>
    </row>
    <row r="6">
      <c r="A6" t="s"><v>5</v></c>
      <c r="C6"><v>0</v></c>
    </row>
    <row r="7">
      <c r="A7" t="s"><v>6</v></c>
      <c r="C7"><v>425.5</v></c>
    </row>
  </sheetData>
</worksheet>""",
        )
    return buf.getvalue()


class ExcelTests(unittest.TestCase):
    def test_parses_multisheet_xlsx_with_title_banner_zero_and_total_rows(self) -> None:
        parsed = parse_spreadsheet_bytes(_make_sample_xlsx(), filename="honorariums.xlsx")
        self.assertEqual(parsed.sheet_names, ["Notes", "Fall Honorariums"])
        self.assertEqual(parsed.active_sheet, "Fall Honorariums")
        self.assertEqual(len(parsed.requests), 2)
        self.assertEqual(parsed.requests[0].payee_name, "Jordan Patel")
        self.assertEqual(parsed.requests[0].formatted_amount, "$250.00")
        self.assertEqual(parsed.requests[1].payee_name, "Maya Chen")
        self.assertEqual(parsed.requests[1].formatted_amount, "$175.50")
        # Both the $0 row and the Total summary row were skipped with notes
        self.assertEqual(len(parsed.notes), 2)

    def test_cli_with_xlsx_and_sheet_flag(self) -> None:
        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp = Path(tmp_dir)
            xlsx_file = tmp / "board.xlsx"
            xlsx_file.write_bytes(_make_sample_xlsx())
            out_dir = tmp / "out"
            rc = cli_main([str(xlsx_file), "--sheet", "Fall Honorariums", "-o", str(out_dir)])
            self.assertEqual(rc, 0)
            self.assertTrue((out_dir / "ChequeReq_01_Jordan_Patel.pdf").is_file())
            self.assertTrue((out_dir / "ChequeReq_02_Maya_Chen.pdf").is_file())
            self.assertTrue((out_dir / "all_cheque_reqs.pdf").is_file())


if __name__ == "__main__":
    unittest.main()
