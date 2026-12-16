/* Client-side UVSS Cheque Requisition Form auto-filler.
 * Runs 100% locally in the browser using pdf-lib, SheetJS (XLSX), and JSZip.
 * Also exports core parsing/PDF helpers when loaded in Node for testing.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) {
    module.exports = factory();
  } else {
    root.ChequeReqApp = factory();
  }
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  const DEFAULT_VALUES = {
    for_payment_of: "Fall Honorarium",
    requested_by: "Donovan Wood-Gaines",
    department: "UVSS Board",
    requestor_email: "finance@uvss.ca",
    date_requested: "2026-12-15",
    account_name: "Honorarium",
    account_code: "7215",
    department_code: "530",
    approved_by: "Donovan Wood-Gaines",
    delivery: "",
    pickup_by: "",
    mail_address: "",
  };

  const SAMPLE_CSV = [
    "name,total amount",
    "Jordan Patel,250.00",
    "Maya Chen,$175.50",
    "Alex Rivera,1200",
  ].join("\n");

  // Canonical field -> accepted normalized headers (ordered by priority)
  const COLUMN_ALIASES = {
    payee_name: [
      "name",
      "payee_name",
      "payee",
      "full_name",
      "recipient",
      "recipient_name",
      "payable_to",
      "issue_cheque_payable_to",
    ],
    amount: [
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
    ],
    payee_email: [
      "email",
      "payee_email",
      "payees_email",
      "recipient_email",
      "email_address",
      "e_mail",
    ],
    for_payment_of: ["for_payment_of", "payment_of", "description", "reason", "memo"],
    requested_by: ["requested_by", "requestor", "requester"],
    department: ["department", "of", "organization", "org", "board", "club"],
    requestor_email: ["requestor_email", "requester_email", "requestors_email"],
    date_requested: ["date_requested", "date"],
    account_name: ["account_name", "name_of_account_charged", "account"],
    account_code: ["account_code"],
    department_code: ["department_code", "dept_code"],
    approved_by: ["approved_by", "approver"],
    delivery: ["delivery", "delivery_method", "delivery_option"],
    pickup_by: ["pickup_by", "pick_up_by"],
    mail_address: ["mail_address", "mailing_address", "address"],
  };

  const SUMMARY_ROW_NAMES = new Set(["total", "totals", "grand total", "subtotal", "sum"]);

  function normalizeHeader(raw) {
    return String(raw == null ? "" : raw)
      .replace(/^\ufeff/, "")
      .trim()
      .toLowerCase()
      .replace(/['\u2019]/g, "")
      .replace(/[^a-z0-9]+/g, "_")
      .replace(/^_+|_+$/g, "");
  }

  function sanitizeWinAnsi(text) {
    if (text == null) return "";
    let s = String(text)
      .replace(/[\u200B-\u200D\uFEFF]/g, "")
      .replace(/[\u2018\u2019]/g, "'")
      .replace(/[\u201C\u201D]/g, '"')
      .replace(/[\u2013\u2014]/g, "-")
      .replace(/\u00A0/g, " ");
    // Keep WinAnsi-compatible code points (ASCII + Latin-1 supplement); drop unsupported glyphs safely
    let out = "";
    for (let i = 0; i < s.length; i++) {
      const code = s.charCodeAt(i);
      if ((code >= 0x20 && code <= 0x7e) || (code >= 0xa0 && code <= 0xff)) {
        out += s[i];
      }
    }
    return out;
  }

  function formatCents(cents) {
    const dollars = (cents / 100).toFixed(2);
    const parts = dollars.split(".");
    parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ",");
    return "$" + parts.join(".");
  }

  function parseAmountCents(raw, rowNumber, allowZero) {
    const str = String(raw == null ? "" : raw).trim();
    if (!str) {
      throw new Error(`Row ${rowNumber}: amount is empty.`);
    }
    const cleaned = str
      .replace(/\b(?:cad|usd)\b/gi, "")
      .replace(/[$,]/g, "")
      .trim();
    if (allowZero && (cleaned === "-" || cleaned === "—" || cleaned === "–")) {
      return 0;
    }
    const num = Number(cleaned);
    if (!Number.isFinite(num) || cleaned === "") {
      throw new Error(`Row ${rowNumber}: invalid amount '${str}'.`);
    }
    const cents = Math.round(num * 100);
    if (cents < 0 || (cents === 0 && !allowZero)) {
      throw new Error(`Row ${rowNumber}: amount must be positive (got '${str}').`);
    }
    return cents;
  }

  function resolveHeaderIndices(headers) {
    const normToIdx = new Map();
    for (let i = 0; i < headers.length; i++) {
      const norm = normalizeHeader(headers[i]);
      if (norm && !normToIdx.has(norm)) {
        normToIdx.set(norm, i);
      }
    }
    const mapping = {};
    for (const [canonical, aliases] of Object.entries(COLUMN_ALIASES)) {
      for (const alias of aliases) {
        if (normToIdx.has(alias)) {
          mapping[canonical] = normToIdx.get(alias);
          break;
        }
      }
    }
    const missing = [];
    if (mapping.payee_name === undefined) missing.push("name");
    if (mapping.amount === undefined) missing.push("total amount");
    if (missing.length > 0) {
      const found = headers
        .map((h) => String(h == null ? "" : h).trim())
        .filter(Boolean)
        .map((h) => `'${h}'`)
        .join(", ");
      throw new Error(
        `Spreadsheet is missing required column(s): ${missing.join(", ")}. ` +
          `Found headers: ${found || "(none)"}. ` +
          `Expected columns: name, total amount (optional: email).`
      );
    }
    return mapping;
  }

  function rowWarnings(req) {
    const warnings = [];
    const payeeNorm = req.payee_name.trim().toLowerCase();
    if (payeeNorm && payeeNorm === req.requested_by.trim().toLowerCase()) {
      warnings.push(
        `Row ${req.row_number} (${req.payee_name}): payee matches 'Requested by' ('${req.requested_by}'). UVSS policy states the requestor cannot be the payee.`
      );
    }
    if (payeeNorm && payeeNorm === req.approved_by.trim().toLowerCase()) {
      warnings.push(
        `Row ${req.row_number} (${req.payee_name}): payee matches 'Approved by' ('${req.approved_by}'). UVSS policy states you cannot approve a cheque payable to yourself.`
      );
    }
    return warnings;
  }

  function cellToString(val) {
    if (val == null) return "";
    return String(val).trim();
  }

  function parseTableRows(rows, defaults, noHeader) {
    const defs = Object.assign({}, DEFAULT_VALUES, defaults || {});
    const requests = [];
    const notes = [];

    if (noHeader) {
      for (let i = 0; i < rows.length; i++) {
        const row = rows[i] || [];
        if (row.every((c) => !cellToString(c))) continue;
        const rowNum = i + 1;
        if (row.length < 2) {
          throw new Error(
            `Row ${rowNum}: expected at least 2 columns (name, total amount), got ${row.length}.`
          );
        }
        const payee_name = cellToString(row[0]);
        let payee_email = "";
        let rawAmount = "";
        if (row.length === 2) {
          rawAmount = cellToString(row[1]);
        } else {
          payee_email = cellToString(row[1]);
          rawAmount = cellToString(row[2]);
        }
        if (!payee_name) throw new Error(`Row ${rowNum}: payee name is empty.`);
        const amount_cents = parseAmountCents(rawAmount, rowNum, false);
        requests.push({
          row_number: rowNum,
          payee_name,
          payee_email,
          amount_cents,
          formatted_amount: formatCents(amount_cents),
          for_payment_of: defs.for_payment_of,
          requested_by: defs.requested_by,
          department: defs.department,
          requestor_email: defs.requestor_email,
          date_requested: defs.date_requested,
          account_name: defs.account_name,
          account_code: defs.account_code,
          department_code: defs.department_code,
          approved_by: defs.approved_by,
          delivery: defs.delivery,
          pickup_by: defs.pickup_by,
          mail_address: defs.mail_address,
        });
      }
    } else {
      const nonEmptyIndices = [];
      for (let i = 0; i < rows.length; i++) {
        const r = rows[i] || [];
        if (r.some((c) => cellToString(c) !== "")) nonEmptyIndices.push(i);
      }
      if (nonEmptyIndices.length === 0) {
        throw new Error("Spreadsheet is empty or missing a header row.");
      }

      let headerRowPos = null;
      let headerMap = null;
      for (const pos of nonEmptyIndices.slice(0, 25)) {
        try {
          headerMap = resolveHeaderIndices(rows[pos]);
          headerRowPos = pos;
          break;
        } catch (_) {
          // continue scanning title banner rows
        }
      }
      if (headerMap === null) {
        resolveHeaderIndices(rows[nonEmptyIndices[0]]);
      }

      const getField = (row, key, fallback) => {
        const idx = headerMap[key];
        if (idx === undefined || idx >= row.length) return fallback || "";
        const val = cellToString(row[idx]);
        return val || fallback || "";
      };

      const dataEntries = [];
      for (let pos = headerRowPos + 1; pos < rows.length; pos++) {
        const r = rows[pos] || [];
        if (r.some((c) => cellToString(c) !== "")) {
          dataEntries.push({ rowNum: pos + 1, row: r });
        }
      }

      for (let i = 0; i < dataEntries.length; i++) {
        const { rowNum, row } = dataEntries[i];
        const payee_name = getField(row, "payee_name", "");
        const payee_email = getField(row, "payee_email", "");
        const rawAmount = getField(row, "amount", "");

        if (SUMMARY_ROW_NAMES.has(payee_name.toLowerCase())) {
          notes.push(`Row ${rowNum}: skipped summary row ('${payee_name}').`);
          continue;
        }

        if (!payee_name) {
          const remainingNamed = dataEntries.slice(i + 1).some(({ row: later }) => {
            const n = getField(later, "payee_name", "");
            return n && !SUMMARY_ROW_NAMES.has(n.toLowerCase());
          });
          if (!remainingNamed) {
            notes.push(`Row ${rowNum}: skipped trailing summary row with no payee name.`);
            continue;
          }
          throw new Error(`Row ${rowNum}: payee name is empty.`);
        }

        const amount_cents = parseAmountCents(rawAmount, rowNum, true);
        if (amount_cents === 0) {
          notes.push(`Row ${rowNum} (${payee_name}): skipped because total amount is $0.00.`);
          continue;
        }

        requests.push({
          row_number: rowNum,
          payee_name,
          payee_email,
          amount_cents,
          formatted_amount: formatCents(amount_cents),
          for_payment_of: getField(row, "for_payment_of", defs.for_payment_of),
          requested_by: getField(row, "requested_by", defs.requested_by),
          department: getField(row, "department", defs.department),
          requestor_email: getField(row, "requestor_email", defs.requestor_email),
          date_requested: getField(row, "date_requested", defs.date_requested),
          account_name: getField(row, "account_name", defs.account_name),
          account_code: getField(row, "account_code", defs.account_code),
          department_code: getField(row, "department_code", defs.department_code),
          approved_by: getField(row, "approved_by", defs.approved_by),
          delivery: getField(row, "delivery", defs.delivery),
          pickup_by: getField(row, "pickup_by", defs.pickup_by),
          mail_address: getField(row, "mail_address", defs.mail_address),
        });
      }
    }

    if (requests.length === 0) {
      throw new Error("No payee rows found in spreadsheet.");
    }

    const warnings = [...notes];
    for (const r of requests) {
      warnings.push(...rowWarnings(r));
    }
    const total_cents = requests.reduce((sum, r) => sum + r.amount_cents, 0);
    return {
      requests,
      notes,
      warnings,
      total_cents,
      total_formatted: formatCents(total_cents),
    };
  }

  function sheetToRows(XLSX, workbook, sheetName) {
    const ws = workbook.Sheets[sheetName];
    if (!ws) return [];
    return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: "" });
  }

  function parseWorkbook(XLSX, workbook, defaults, noHeader, requestedSheet) {
    const sheetNames = workbook.SheetNames || [];
    if (sheetNames.length === 0) {
      throw new Error("No worksheets found in spreadsheet.");
    }

    if (requestedSheet) {
      if (!workbook.Sheets[requestedSheet]) {
        throw new Error(
          `Worksheet '${requestedSheet}' not found. Available sheets: ${sheetNames.join(", ")}.`
        );
      }
      const rows = sheetToRows(XLSX, workbook, requestedSheet);
      const parsed = parseTableRows(rows, defaults, noHeader);
      return Object.assign(parsed, { sheet_names: sheetNames, active_sheet: requestedSheet });
    }

    let firstError = null;
    for (const name of sheetNames) {
      try {
        const rows = sheetToRows(XLSX, workbook, name);
        const parsed = parseTableRows(rows, defaults, noHeader);
        return Object.assign(parsed, { sheet_names: sheetNames, active_sheet: name });
      } catch (err) {
        if (!firstError) firstError = err;
      }
    }
    throw firstError;
  }

  function parseCsvString(XLSX, csvText, defaults, noHeader) {
    const cleaned = String(csvText || "").replace(/^\ufeff/, "");
    const wb = XLSX.read(cleaned, { type: "string" });
    const rows = sheetToRows(XLSX, wb, wb.SheetNames[0]);
    const parsed = parseTableRows(rows, defaults, noHeader);
    return Object.assign(parsed, { sheet_names: [], active_sheet: null });
  }

  function fitFontSize(text, font, maxWidth, preferredSize, minSize) {
    let size = preferredSize;
    const floor = minSize || 7.0;
    while (size > floor) {
      if (font.widthOfTextAtSize(text, size) <= maxWidth) return size;
      size -= 0.5;
    }
    return floor;
  }

  function drawFittedText(page, text, opts) {
    const safe = sanitizeWinAnsi(text);
    if (!safe) return;
    const font = opts.font;
    const size = fitFontSize(safe, font, opts.maxWidth, opts.fontSize || 10.5, 7.0);
    const width = font.widthOfTextAtSize(safe, size);
    let drawX = opts.x;
    if (opts.align === "center") {
      drawX = opts.x - width / 2;
    } else if (opts.align === "right") {
      drawX = opts.x - width;
    }
    page.drawText(safe, {
      x: drawX,
      y: opts.y,
      size,
      font,
      color: opts.color,
    });
  }

  function drawCheckmark(page, x, y, size, color) {
    const pad = 2.0;
    page.drawLine({
      start: { x: x + pad, y: y + pad },
      end: { x: x + size - pad, y: y + size - pad },
      thickness: 1.2,
      color,
    });
    page.drawLine({
      start: { x: x + pad, y: y + size - pad },
      end: { x: x + size - pad, y: y + pad },
      thickness: 1.2,
      color,
    });
  }

  function drawRequestOnPage(PDFLib, page, req, fontRegular, fontBold) {
    const ink = PDFLib.rgb(0.05, 0.05, 0.08);

    // --- Section 1: General Information ---
    drawFittedText(page, req.payee_name, { x: 176.0, y: 657.8, maxWidth: 382.0, font: fontRegular, fontSize: 10.5, color: ink });
    drawFittedText(page, req.payee_email, { x: 130.0, y: 632.0, maxWidth: 426.0, font: fontRegular, fontSize: 10.5, color: ink });
    drawFittedText(page, req.for_payment_of, { x: 135.0, y: 606.8, maxWidth: 424.0, font: fontRegular, fontSize: 10.5, color: ink });
    drawFittedText(page, req.requested_by, { x: 134.0, y: 575.6, maxWidth: 182.0, font: fontRegular, fontSize: 10.5, color: ink });
    drawFittedText(page, req.department, { x: 334.0, y: 575.6, maxWidth: 224.0, font: fontRegular, fontSize: 10.5, color: ink });
    drawFittedText(page, req.requestor_email, { x: 148.0, y: 544.8, maxWidth: 180.0, font: fontRegular, fontSize: 10.5, color: ink });
    drawFittedText(page, req.date_requested, { x: 411.0, y: 544.8, maxWidth: 165.0, font: fontRegular, fontSize: 10.5, color: ink });

    // --- Section 2: Delivery Information (optional) ---
    const deliveryNorm = String(req.delivery || "")
      .trim()
      .toLowerCase()
      .replace(/[^a-z]+/g, "_")
      .replace(/^_+|_+$/g, "");
    if (["pickup", "pick_up", "pickup_payee", "pick_up_by_payee", "payee"].includes(deliveryNorm)) {
      drawCheckmark(page, 60.0, 495.67, 10.45, ink);
    } else if (["pickup_other", "pick_up_other", "other", "pick_up_by"].includes(deliveryNorm)) {
      drawCheckmark(page, 60.0, 474.55, 9.96, ink);
      if (req.pickup_by) {
        drawFittedText(page, req.pickup_by, { x: 118.0, y: 476.6, maxWidth: 124.0, font: fontRegular, fontSize: 9.5, color: ink });
      }
    } else if (["mail", "mailed"].includes(deliveryNorm)) {
      drawCheckmark(page, 276.05, 495.79, 9.96, ink);
      if (req.mail_address) {
        const lines = String(req.mail_address)
          .split(/[\n;|]+/)
          .map((s) => s.trim())
          .filter(Boolean)
          .slice(0, 3);
        const ys = [476.4, 456.2, 436.1];
        for (let i = 0; i < lines.length; i++) {
          drawFittedText(page, lines[i], { x: 278.0, y: ys[i], maxWidth: 246.0, font: fontRegular, fontSize: 9.5, color: ink });
        }
      }
    }

    // --- Section 3: Payment Information ---
    const row1Y = 363.2;
    drawFittedText(page, req.account_name, { x: 44.0, y: row1Y, maxWidth: 237.0, font: fontRegular, fontSize: 10.0, color: ink });
    drawFittedText(page, req.account_code, { x: 331.5, y: row1Y, maxWidth: 82.0, font: fontRegular, fontSize: 10.0, align: "center", color: ink });
    drawFittedText(page, req.department_code, { x: 422.5, y: row1Y, maxWidth: 84.0, font: fontRegular, fontSize: 10.0, align: "center", color: ink });
    drawFittedText(page, req.formatted_amount, { x: 558.0, y: row1Y, maxWidth: 86.0, font: fontRegular, fontSize: 10.0, align: "right", color: ink });

    // Total amount requested
    drawFittedText(page, req.formatted_amount, { x: 558.0, y: 257.1, maxWidth: 86.0, font: fontBold, fontSize: 10.0, align: "right", color: ink });

    // --- Section 4: Approval ---
    drawFittedText(page, req.approved_by, { x: 109.0, y: 189.6, maxWidth: 162.0, font: fontRegular, fontSize: 10.5, color: ink });
  }

  function safeFilenameSlug(name) {
    const slug = String(name || "")
      .trim()
      .replace(/[^A-Za-z0-9]+/g, "_")
      .replace(/^_+|_+$/g, "");
    return slug || "payee";
  }

  async function buildSinglePdfBytes(PDFLib, templateBytes, req) {
    const doc = await PDFLib.PDFDocument.load(templateBytes);
    const fontRegular = await doc.embedFont(PDFLib.StandardFonts.Helvetica);
    const fontBold = await doc.embedFont(PDFLib.StandardFonts.HelveticaBold);
    drawRequestOnPage(PDFLib, doc.getPage(0), req, fontRegular, fontBold);
    return doc.save();
  }

  async function buildCombinedPdfBytes(PDFLib, templateBytes, requests) {
    const srcDoc = await PDFLib.PDFDocument.load(templateBytes);
    const outDoc = await PDFLib.PDFDocument.create();
    const fontRegular = await outDoc.embedFont(PDFLib.StandardFonts.Helvetica);
    const fontBold = await outDoc.embedFont(PDFLib.StandardFonts.HelveticaBold);

    for (const req of requests) {
      const [copiedPage] = await outDoc.copyPages(srcDoc, [0]);
      outDoc.addPage(copiedPage);
      drawRequestOnPage(PDFLib, copiedPage, req, fontRegular, fontBold);
    }
    return outDoc.save();
  }

  async function buildZipBlob(PDFLib, JSZip, templateBytes, requests) {
    const zip = new JSZip();
    const padWidth = Math.max(2, String(requests.length).length);
    for (let i = 0; i < requests.length; i++) {
      const req = requests[i];
      const num = String(i + 1).padStart(padWidth, "0");
      const filename = `ChequeReq_${num}_${safeFilenameSlug(req.payee_name)}.pdf`;
      const pdfBytes = await buildSinglePdfBytes(PDFLib, templateBytes, req);
      zip.file(filename, pdfBytes);
    }
    const combinedBytes = await buildCombinedPdfBytes(PDFLib, templateBytes, requests);
    zip.file("all_cheque_reqs.pdf", combinedBytes);
    return zip.generateAsync({ type: "uint8array" });
  }

  return {
    DEFAULT_VALUES,
    SAMPLE_CSV,
    normalizeHeader,
    sanitizeWinAnsi,
    formatCents,
    parseAmountCents,
    resolveHeaderIndices,
    parseTableRows,
    parseWorkbook,
    parseCsvString,
    safeFilenameSlug,
    buildSinglePdfBytes,
    buildCombinedPdfBytes,
    buildZipBlob,
  };
});
