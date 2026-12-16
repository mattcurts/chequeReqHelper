#!/usr/bin/env node
"use strict";

const assert = require("node:assert/strict");
const { execFileSync } = require("node:child_process");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");

const rootDir = path.resolve(__dirname, "..");
const PDFLib = require(path.join(rootDir, "assets/vendor/pdf-lib.min.js"));
const XLSX = require(path.join(rootDir, "assets/vendor/xlsx.full.min.js"));
const JSZip = require(path.join(rootDir, "assets/vendor/jszip.min.js"));
const App = require(path.join(rootDir, "assets/app.js"));

async function main() {
  // 1. Test multi-sheet Excel workbook with title banner, $0 row, and Total row
  const wb = XLSX.utils.book_new();
  const notesWs = XLSX.utils.aoa_to_sheet([["Internal notes only"]]);
  const mainWs = XLSX.utils.aoa_to_sheet([
    ["UVSS Fall 2026 Honorarium Tracker"],
    [],
    ["Name", "Amount", "Total Amount"],
    ["Jordan Patel", 50, 250.00000000000003],
    ["Maya Chen", 25, "$175.50"],
    ["Zero Person", 0, 0],
    ["Total", 75, 425.5],
  ]);
  XLSX.utils.book_append_sheet(wb, notesWs, "Notes");
  XLSX.utils.book_append_sheet(wb, mainWs, "Fall Honorariums");

  const xlsxBuf = XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
  const reloadedWb = XLSX.read(xlsxBuf, { type: "buffer" });

  const parsed = App.parseWorkbook(XLSX, reloadedWb, App.DEFAULT_VALUES, false);
  assert.deepEqual(parsed.sheet_names, ["Notes", "Fall Honorariums"]);
  assert.equal(parsed.active_sheet, "Fall Honorariums");
  assert.equal(parsed.requests.length, 2);
  assert.equal(parsed.requests[0].payee_name, "Jordan Patel");
  assert.equal(parsed.requests[0].formatted_amount, "$250.00");
  assert.equal(parsed.requests[0].requested_by, "Donovan Wood-Gaines");
  assert.equal(parsed.requests[0].approved_by, "Donovan Wood-Gaines");
  assert.equal(parsed.requests[1].payee_name, "Maya Chen");
  assert.equal(parsed.requests[1].formatted_amount, "$175.50");
  assert.equal(parsed.total_formatted, "$425.50");
  assert.equal(parsed.notes.length, 2);

  // 2. Test CSV parsing (2-column and optional email)
  const csvParsed = App.parseCsvString(XLSX, App.SAMPLE_CSV, App.DEFAULT_VALUES, false);
  assert.equal(csvParsed.requests.length, 3);
  assert.equal(csvParsed.total_formatted, "$1,625.50");

  // 3. Test PDF generation (single, combined, and ZIP) with pdf-lib
  const templateBytes = fs.readFileSync(path.join(rootDir, "assets/ChequeReqForm2021.pdf"));
  const combinedBytes = await App.buildCombinedPdfBytes(PDFLib, templateBytes, parsed.requests);
  const zipBytes = await App.buildZipBlob(PDFLib, JSZip, templateBytes, parsed.requests);

  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "cheque_js_test_"));
  try {
    const combinedPath = path.join(tmpDir, "all_cheque_reqs.pdf");
    fs.writeFileSync(combinedPath, combinedBytes);

    const npages = execFileSync("qpdf", ["--show-npages", combinedPath], { encoding: "utf8" }).trim();
    assert.equal(npages, "2");

    const extracted = execFileSync("pdftotext", [combinedPath, "-"], { encoding: "utf8" });
    for (const expected of [
      "Jordan Patel",
      "Maya Chen",
      "Fall Honorarium",
      "Donovan Wood-Gaines",
      "UVSS Board",
      "finance@uvss.ca",
      "2026-12-15",
      "Honorarium",
      "7215",
      "530",
      "$250.00",
      "$175.50",
    ]) {
      assert.ok(extracted.includes(expected), `Missing expected text in PDF: ${expected}`);
    }

    const zip = await JSZip.loadAsync(zipBytes);
    const zipNames = Object.keys(zip.files).sort();
    assert.deepEqual(zipNames, [
      "ChequeReq_01_Jordan_Patel.pdf",
      "ChequeReq_02_Maya_Chen.pdf",
      "all_cheque_reqs.pdf",
    ]);
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }

  console.log("All client-side JS/Excel/pdf-lib/JSZip tests passed!");
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
