#!/usr/bin/env python3
"""Lightweight local web UI for the UVSS Cheque Requisition Form auto-filler.

Usage:
    python3 web.py [--host 127.0.0.1] [--port 8765]
"""

from __future__ import annotations

import argparse
import base64
import binascii
import io
import json
import os
import tempfile
import zipfile
from decimal import Decimal
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any

from fill_cheque_reqs import (
    DEFAULT_TEMPLATE,
    DEFAULT_VALUES,
    FormDefaults,
    generate_batch,
    parse_spreadsheet_bytes,
)

SAMPLE_CSV_PATH = Path(__file__).resolve().parent / "sample_payees.csv"

HTML_PAGE = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>UVSS Cheque Requisition Auto-Filler</title>
<style>
  :root {
    --bg: #f6f7f9;
    --card: #ffffff;
    --border: #dcdfe6;
    --text: #1a1d24;
    --muted: #5c6475;
    --accent: #111827;
    --accent-hover: #2563eb;
    --warn-bg: #fff8e6;
    --warn-border: #f0c36d;
    --warn-text: #7a4f01;
    --err-bg: #fef2f2;
    --err-border: #fca5a5;
    --err-text: #991b1b;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
    background: var(--bg);
    color: var(--text);
    line-height: 1.45;
  }
  .container {
    max-width: 980px;
    margin: 28px auto;
    padding: 0 20px 48px;
  }
  header {
    display: flex;
    align-items: baseline;
    justify-content: space-between;
    flex-wrap: wrap;
    gap: 8px;
    margin-bottom: 20px;
  }
  h1 { font-size: 1.45rem; margin: 0; }
  .subtitle { color: var(--muted); font-size: 0.92rem; margin: 4px 0 0; }
  .grid {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 18px;
  }
  @media (max-width: 820px) { .grid { grid-template-columns: 1fr; } }
  .card {
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 18px 20px;
    box-shadow: 0 1px 2px rgba(0, 0, 0, 0.03);
  }
  .card h2 {
    margin: 0 0 12px;
    font-size: 1.02rem;
    border-bottom: 1px solid #eef0f4;
    padding-bottom: 8px;
  }
  .field-grid {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 10px 12px;
  }
  .field-full { grid-column: 1 / -1; }
  label {
    display: block;
    font-size: 0.8rem;
    font-weight: 600;
    color: var(--muted);
    margin-bottom: 4px;
  }
  input[type="text"], input[type="email"], select, textarea {
    width: 100%;
    padding: 8px 10px;
    border: 1px solid var(--border);
    border-radius: 6px;
    font-size: 0.9rem;
    font-family: inherit;
    background: #fff;
  }
  textarea {
    font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
    font-size: 0.84rem;
    min-height: 170px;
    resize: vertical;
  }
  .dropzone {
    border: 2px dashed var(--border);
    border-radius: 8px;
    padding: 14px;
    text-align: center;
    cursor: pointer;
    margin-bottom: 10px;
    background: #fafbfc;
    transition: border-color 0.15s, background 0.15s;
  }
  .dropzone.dragover { border-color: var(--accent-hover); background: #eff6ff; }
  .dropzone small { display: block; color: var(--muted); margin-top: 4px; }
  .row-actions {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    flex-wrap: wrap;
    margin-top: 10px;
  }
  .checkbox-inline {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    font-size: 0.86rem;
    color: var(--text);
    font-weight: 400;
    margin: 0;
    cursor: pointer;
  }
  button {
    appearance: none;
    border: 1px solid transparent;
    border-radius: 7px;
    padding: 9px 15px;
    font-size: 0.9rem;
    font-weight: 600;
    cursor: pointer;
    background: var(--accent);
    color: #fff;
    transition: background 0.15s, opacity 0.15s;
  }
  button:hover:not(:disabled) { background: var(--accent-hover); }
  button:disabled { opacity: 0.5; cursor: not-allowed; }
  button.secondary {
    background: #fff;
    color: var(--text);
    border-color: var(--border);
  }
  button.secondary:hover:not(:disabled) { background: #f3f4f6; }
  .actions-bar {
    display: flex;
    gap: 10px;
    flex-wrap: wrap;
    margin-top: 16px;
  }
  .banner {
    padding: 10px 13px;
    border-radius: 7px;
    font-size: 0.88rem;
    margin-top: 14px;
    display: none;
  }
  .banner.show { display: block; }
  .banner.error { background: var(--err-bg); border: 1px solid var(--err-border); color: var(--err-text); }
  .banner.warn { background: var(--warn-bg); border: 1px solid var(--warn-border); color: var(--warn-text); }
  .preview-card { margin-top: 18px; }
  table {
    width: 100%;
    border-collapse: collapse;
    font-size: 0.88rem;
  }
  th, td {
    text-align: left;
    padding: 8px 10px;
    border-bottom: 1px solid #eef0f4;
  }
  th { font-size: 0.78rem; text-transform: uppercase; letter-spacing: 0.03em; color: var(--muted); }
  td.num, th.num { text-align: right; font-variant-numeric: tabular-nums; }
  .summary-pill {
    font-size: 0.85rem;
    color: var(--muted);
    font-weight: 500;
  }
  .file-pill {
    display: none;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    padding: 8px 11px;
    border-radius: 7px;
    background: #eff6ff;
    border: 1px solid #bfdbfe;
    color: #1e3a8a;
    font-size: 0.86rem;
    margin-bottom: 10px;
  }
  .file-pill.show { display: flex; }
  .sheet-picker {
    display: none;
    margin-bottom: 10px;
  }
  .sheet-picker.show { display: block; }
</style>
</head>
<body>
<div class="container">
  <header>
    <div>
      <h1>UVSS Cheque Requisition Auto-Filler</h1>
      <p class="subtitle">Upload an <strong>Excel (.xlsx, .xlsm, .xls, .ods)</strong> or <strong>CSV</strong> file with <strong>name</strong> and <strong>total amount</strong> columns (optional: email) to generate filled ChequeReqForm2021 PDFs.</p>
    </div>
  </header>

  <div class="grid">
    <section class="card">
      <h2>1. Payees Spreadsheet (Excel or CSV)</h2>
      <div id="dropzone" class="dropzone">
        <strong>Drop Excel or CSV file here</strong> or click to browse
        <small>Supports .xlsx, .xlsm, .xls, .ods, .csv · Columns: name, total amount (optional: email)</small>
        <input id="fileInput" type="file" accept=".xlsx,.xlsm,.xls,.ods,.csv,.tsv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv" hidden />
      </div>
      <div id="filePill" class="file-pill">
        <span id="filePillLabel"></span>
        <button type="button" class="secondary" id="clearFileBtn" style="padding:4px 10px; font-size:0.8rem;">Clear</button>
      </div>
      <div id="sheetPicker" class="sheet-picker">
        <label for="sheetSelect">Worksheet</label>
        <select id="sheetSelect"></select>
      </div>
      <textarea id="csvText" placeholder="Or paste CSV here:&#10;name,total amount&#10;Jordan Patel,250.00"></textarea>
      <div class="row-actions">
        <label class="checkbox-inline">
          <input id="noHeader" type="checkbox" />
          Spreadsheet has no header row (name, total amount)
        </label>
        <div style="display:flex; gap:8px;">
          <button type="button" class="secondary" id="loadSampleBtn">Load Sample</button>
          <button type="button" class="secondary" id="previewBtn">Preview Rows</button>
        </div>
      </div>
    </section>

    <section class="card">
      <h2>2. Default Form Fields</h2>
      <div class="field-grid">
        <div class="field-full">
          <label for="for_payment_of">For payment of</label>
          <input id="for_payment_of" type="text" />
        </div>
        <div>
          <label for="requested_by">Requested by</label>
          <input id="requested_by" type="text" />
        </div>
        <div>
          <label for="department">of (Department / Board)</label>
          <input id="department" type="text" />
        </div>
        <div>
          <label for="requestor_email">Requestor's email</label>
          <input id="requestor_email" type="email" />
        </div>
        <div>
          <label for="date_requested">Date requested</label>
          <input id="date_requested" type="text" />
        </div>
        <div class="field-full">
          <label for="account_name">Name of Account Charged</label>
          <input id="account_name" type="text" />
        </div>
        <div>
          <label for="account_code">Account Code</label>
          <input id="account_code" type="text" />
        </div>
        <div>
          <label for="department_code">Department Code</label>
          <input id="department_code" type="text" />
        </div>
        <div>
          <label for="approved_by">(1) Approved by</label>
          <input id="approved_by" type="text" />
        </div>
        <div>
          <label for="delivery">Delivery (optional)</label>
          <select id="delivery">
            <option value="">Leave blank</option>
            <option value="pickup">Pick up by payee</option>
            <option value="pickup_other">Pick up by other</option>
            <option value="mail">Mail</option>
          </select>
        </div>
      </div>
    </section>
  </div>

  <div id="errorBanner" class="banner error"></div>
  <div id="warnBanner" class="banner warn"></div>

  <section class="card preview-card">
    <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom:10px;">
      <h2 style="margin:0; border:none; padding:0;">3. Preview &amp; Generate</h2>
      <span id="summaryPill" class="summary-pill">No rows parsed yet</span>
    </div>
    <div id="previewTableWrap"></div>
    <div class="actions-bar">
      <button type="button" id="downloadCombinedBtn">Download Combined PDF</button>
      <button type="button" class="secondary" id="downloadZipBtn">Download ZIP (Individual + Combined PDFs)</button>
    </div>
  </section>
</div>

<script>
const DEFAULTS = __DEFAULTS_JSON__;
const SAMPLE_CSV = __SAMPLE_CSV_JSON__;

for (const [key, val] of Object.entries(DEFAULTS)) {
  const el = document.getElementById(key);
  if (el) el.value = val;
}

const dropzone = document.getElementById("dropzone");
const fileInput = document.getElementById("fileInput");
const filePill = document.getElementById("filePill");
const filePillLabel = document.getElementById("filePillLabel");
const clearFileBtn = document.getElementById("clearFileBtn");
const sheetPicker = document.getElementById("sheetPicker");
const sheetSelect = document.getElementById("sheetSelect");
const csvText = document.getElementById("csvText");
const noHeader = document.getElementById("noHeader");
const errorBanner = document.getElementById("errorBanner");
const warnBanner = document.getElementById("warnBanner");
const previewTableWrap = document.getElementById("previewTableWrap");
const summaryPill = document.getElementById("summaryPill");

let uploadedFile = null; // { name: string, b64: string }

function showError(msg) {
  errorBanner.textContent = msg || "";
  errorBanner.classList.toggle("show", Boolean(msg));
}
function showWarnings(list) {
  if (!list || !list.length) {
    warnBanner.textContent = "";
    warnBanner.classList.remove("show");
    return;
  }
  warnBanner.innerHTML = "<strong>Heads up:</strong><br>" + list.map(escapeHtml).join("<br>");
  warnBanner.classList.add("show");
}
function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, c => ({ "&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;" }[c]));
}

function arrayBufferToBase64(buffer) {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = "";
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function clearUploadedFile() {
  uploadedFile = null;
  fileInput.value = "";
  filePill.classList.remove("show");
  sheetPicker.classList.remove("show");
  sheetSelect.innerHTML = "";
}

function hasInput() {
  return Boolean(uploadedFile) || Boolean(csvText.value.trim());
}

function collectPayload(mode) {
  const defaults = {};
  for (const key of Object.keys(DEFAULTS)) {
    const el = document.getElementById(key);
    if (el) defaults[key] = el.value;
  }
  const payload = {
    no_header: noHeader.checked,
    defaults,
    mode,
  };
  if (uploadedFile) {
    payload.file_name = uploadedFile.name;
    payload.file_b64 = uploadedFile.b64;
    if (sheetSelect.value) payload.sheet_name = sheetSelect.value;
  } else {
    payload.csv_text = csvText.value;
  }
  return payload;
}

async function handleSelectedFile(file) {
  if (!file) return;
  const lower = file.name.toLowerCase();
  const isExcel = lower.endsWith(".xlsx") || lower.endsWith(".xlsm") || lower.endsWith(".xls") || lower.endsWith(".ods");
  if (isExcel) {
    const buf = await file.arrayBuffer();
    uploadedFile = { name: file.name, b64: arrayBufferToBase64(buf) };
    csvText.value = "";
    sheetSelect.innerHTML = "";
    sheetPicker.classList.remove("show");
    filePillLabel.textContent = `Loaded spreadsheet: ${file.name}`;
    filePill.classList.add("show");
  } else {
    clearUploadedFile();
    csvText.value = await file.text();
  }
  await runPreview();
}

dropzone.addEventListener("click", () => fileInput.click());
dropzone.addEventListener("dragover", e => { e.preventDefault(); dropzone.classList.add("dragover"); });
dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
dropzone.addEventListener("drop", async e => {
  e.preventDefault();
  dropzone.classList.remove("dragover");
  await handleSelectedFile(e.dataTransfer.files[0]);
});
fileInput.addEventListener("change", async () => {
  await handleSelectedFile(fileInput.files[0]);
});
clearFileBtn.addEventListener("click", () => {
  clearUploadedFile();
  showError("");
  showWarnings([]);
  previewTableWrap.innerHTML = "";
  summaryPill.textContent = "No rows parsed yet";
});
csvText.addEventListener("input", () => {
  if (uploadedFile && csvText.value.trim()) clearUploadedFile();
});
sheetSelect.addEventListener("change", runPreview);

document.getElementById("loadSampleBtn").addEventListener("click", async () => {
  clearUploadedFile();
  csvText.value = SAMPLE_CSV;
  noHeader.checked = false;
  await runPreview();
});
document.getElementById("previewBtn").addEventListener("click", runPreview);

async function runPreview() {
  showError("");
  showWarnings([]);
  if (!hasInput()) {
    summaryPill.textContent = "Upload an Excel/CSV file or paste CSV first";
    previewTableWrap.innerHTML = "";
    return;
  }
  const resp = await fetch("/api/preview", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(collectPayload("preview")),
  });
  const data = await resp.json();
  if (!resp.ok) {
    showError(data.error || "Failed to parse spreadsheet.");
    previewTableWrap.innerHTML = "";
    summaryPill.textContent = "Error";
    return;
  }
  if (data.sheet_names && data.sheet_names.length > 1) {
    const prev = sheetSelect.value;
    sheetSelect.innerHTML = data.sheet_names
      .map(s => `<option value="${escapeHtml(s)}">${escapeHtml(s)}</option>`)
      .join("");
    sheetSelect.value = data.active_sheet || prev || data.sheet_names[0];
    sheetPicker.classList.add("show");
  } else {
    sheetPicker.classList.remove("show");
  }
  if (uploadedFile && data.active_sheet) {
    filePillLabel.textContent = `Loaded spreadsheet: ${uploadedFile.name} (Sheet: ${data.active_sheet})`;
  }
  showWarnings(data.warnings);
  summaryPill.textContent = `${data.rows.length} form(s) · Total ${data.total_formatted}`;
  const hasEmail = data.rows.some(r => r.payee_email);
  const rowsHtml = data.rows.map((r, i) => `
    <tr>
      <td>${i + 1}</td>
      <td>${escapeHtml(r.payee_name)}</td>
      ${hasEmail ? `<td>${escapeHtml(r.payee_email)}</td>` : ""}
      <td>${escapeHtml(r.for_payment_of)}</td>
      <td>${escapeHtml(r.account_name)} (${escapeHtml(r.account_code)}/${escapeHtml(r.department_code)})</td>
      <td class="num">${escapeHtml(r.formatted_amount)}</td>
    </tr>
  `).join("");
  previewTableWrap.innerHTML = `
    <table>
      <thead>
        <tr><th>#</th><th>Payee</th>${hasEmail ? "<th>Email</th>" : ""}<th>For Payment Of</th><th>Account</th><th class="num">Total Amount</th></tr>
      </thead>
      <tbody>${rowsHtml}</tbody>
    </table>
  `;
}

async function generateAndDownload(mode, btn) {
  showError("");
  if (!hasInput()) {
    showError("Please upload an Excel/CSV file or paste CSV first.");
    return;
  }
  const origText = btn.textContent;
  btn.disabled = true;
  btn.textContent = "Generating...";
  try {
    const resp = await fetch("/api/generate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(collectPayload(mode)),
    });
    if (!resp.ok) {
      const data = await resp.json().catch(() => ({}));
      showError(data.error || "Generation failed.");
      return;
    }
    const blob = await resp.blob();
    const filename = mode === "zip" ? "cheque_requisitions.zip" : "all_cheque_reqs.pdf";
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    await runPreview();
  } finally {
    btn.disabled = false;
    btn.textContent = origText;
  }
}

document.getElementById("downloadCombinedBtn").addEventListener("click", e => generateAndDownload("combined", e.currentTarget));
document.getElementById("downloadZipBtn").addEventListener("click", e => generateAndDownload("zip", e.currentTarget));
</script>
</body>
</html>
"""


def _build_defaults(raw: dict[str, Any] | None) -> FormDefaults:
    raw = raw or {}
    merged = {k: str(raw.get(k, v)) for k, v in DEFAULT_VALUES.items()}
    return FormDefaults(**merged)


def _render_html() -> bytes:
    sample_text = SAMPLE_CSV_PATH.read_text(encoding="utf-8") if SAMPLE_CSV_PATH.is_file() else ""
    page = HTML_PAGE.replace("__DEFAULTS_JSON__", json.dumps(DEFAULT_VALUES)).replace(
        "__SAMPLE_CSV_JSON__", json.dumps(sample_text)
    )
    return page.encode("utf-8")


class ChequeReqHandler(BaseHTTPRequestHandler):
    template_pdf: Path = DEFAULT_TEMPLATE

    def _send_json(self, status: int, payload: dict[str, Any]) -> None:
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _read_json_body(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length", "0"))
        if length <= 0 or length > 25 * 1024 * 1024:
            raise ValueError("Request body is empty or too large (max 25 MB).")
        raw = self.rfile.read(length)
        data = json.loads(raw.decode("utf-8"))
        if not isinstance(data, dict):
            raise ValueError("Invalid JSON payload.")
        return data

    def do_GET(self) -> None:
        if self.path == "/healthz":
            body = b"ok\n"
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "text/plain; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return
        if self.path in ("/", "/index.html"):
            body = _render_html()
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return
        self.send_error(HTTPStatus.NOT_FOUND)

    def do_POST(self) -> None:
        try:
            payload = self._read_json_body()
            no_header = bool(payload.get("no_header", False))
            defaults = _build_defaults(payload.get("defaults"))
            sheet_name = str(payload.get("sheet_name") or "").strip() or None
            if payload.get("file_b64"):
                file_name = str(payload.get("file_name") or "upload.xlsx")
                raw_bytes = base64.b64decode(str(payload["file_b64"]), validate=True)
                parsed = parse_spreadsheet_bytes(
                    raw_bytes,
                    filename=file_name,
                    defaults=defaults,
                    no_header=no_header,
                    sheet_name=sheet_name,
                )
            else:
                csv_text = str(payload.get("csv_text", ""))
                parsed = parse_spreadsheet_bytes(
                    csv_text.encode("utf-8"),
                    filename="input.csv",
                    defaults=defaults,
                    no_header=no_header,
                )
            requests = parsed.requests
        except (ValueError, binascii.Error, json.JSONDecodeError, RuntimeError) as exc:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
            return

        if self.path == "/api/preview":
            warnings = parsed.all_warnings()
            total = sum((r.amount for r in requests), Decimal("0.00"))
            self._send_json(
                HTTPStatus.OK,
                {
                    "rows": [
                        {
                            "payee_name": r.payee_name,
                            "payee_email": r.payee_email,
                            "formatted_amount": r.formatted_amount,
                            "for_payment_of": r.for_payment_of,
                            "account_name": r.account_name,
                            "account_code": r.account_code,
                            "department_code": r.department_code,
                        }
                        for r in requests
                    ],
                    "warnings": warnings,
                    "total_formatted": f"${total:,.2f}",
                    "sheet_names": parsed.sheet_names,
                    "active_sheet": parsed.active_sheet,
                },
            )
            return

        if self.path == "/api/generate":
            mode = str(payload.get("mode", "combined"))
            try:
                with tempfile.TemporaryDirectory() as tmp_dir:
                    out_dir = Path(tmp_dir)
                    individual, combined = generate_batch(
                        requests=requests,
                        output_dir=out_dir,
                        template_pdf=self.template_pdf,
                        write_individual=(mode == "zip"),
                        combined_filename="all_cheque_reqs.pdf",
                    )
                    if mode == "zip":
                        buf = io.BytesIO()
                        with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                            for p in individual:
                                zf.write(p, arcname=p.name)
                            if combined:
                                zf.write(combined, arcname=combined.name)
                        content = buf.getvalue()
                        content_type = "application/zip"
                        filename = "cheque_requisitions.zip"
                    else:
                        assert combined is not None
                        content = combined.read_bytes()
                        content_type = "application/pdf"
                        filename = "all_cheque_reqs.pdf"
            except (OSError, RuntimeError, ValueError) as exc:
                self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": str(exc)})
                return

            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
            self.send_header("Content-Length", str(len(content)))
            self.end_headers()
            self.wfile.write(content)
            return

        self.send_error(HTTPStatus.NOT_FOUND)

    def log_message(self, format: str, *args: Any) -> None:
        return


def main() -> int:
    parser = argparse.ArgumentParser(description="Run web UI for ChequeReqForm auto-filler.")
    parser.add_argument("--host", default=os.environ.get("HOST", "127.0.0.1"))
    parser.add_argument("--port", type=int, default=int(os.environ.get("PORT", "8765")))
    parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE)
    args = parser.parse_args()

    ChequeReqHandler.template_pdf = args.template
    server = ThreadingHTTPServer((args.host, args.port), ChequeReqHandler)
    print(f"UVSS Cheque Requisition Auto-Filler running at http://{args.host}:{args.port}")
    print("Press Ctrl+C to stop.")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")
    finally:
        server.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
