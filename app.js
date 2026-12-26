/* global XLSX */
"use strict";

const MONTHS = [
  "January", "February", "March", "April", "May", "June",
  "July", "August", "September", "October", "November", "December"
];
const MONTH_SHORT = MONTHS.map((month) => month.slice(0, 3).toUpperCase());
const INPUT_IDS = ["hn-pl", "sbh-pl", "hn-bills", "sbh-bills", "bmm-invoices"];
const state = { files: {}, result: null };

const $ = (selector) => document.querySelector(selector);
const money = (value) => new Intl.NumberFormat("en-US", {
  style: "currency", currency: "USD", minimumFractionDigits: 2
}).format(Number(value) || 0);
const roundCents = (value) => Math.sign(Number(value)) * Math.round((Math.abs(Number(value)) + Number.EPSILON) * 100) / 100;

function escapeHtml(value) {
  return String(value == null ? "" : value).replace(/[&<>"']/g, (char) => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
  })[char]);
}

function normalize(value) {
  return String(value == null ? "" : value).toLowerCase().replace(/[^a-z0-9]/g, "");
}

function parseAmount(value) {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  if (value == null || String(value).trim() === "") return null;
  let text = String(value).trim();
  const negative = /^\(.*\)$/.test(text);
  text = text.replace(/[,$\s()]/g, "").replace(/%$/, "");
  const amount = Number(text);
  return Number.isFinite(amount) ? (negative ? -amount : amount) : null;
}

function parseDate(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return value;
  if (typeof value === "number" && Number.isFinite(value)) {
    const dateParts = XLSX.SSF.parse_date_code(value);
    if (dateParts) return new Date(dateParts.y, dateParts.m - 1, dateParts.d);
  }
  const text = String(value == null ? "" : value).trim();
  let match = text.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/);
  if (match) {
    let year = Number(match[3]);
    if (year < 100) year += year < 50 ? 2000 : 1900;
    return new Date(year, Number(match[1]) - 1, Number(match[2]));
  }
  match = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (match) return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
  const date = new Date(text);
  return Number.isNaN(date.getTime()) ? null : new Date(date.getFullYear(), date.getMonth(), date.getDate());
}

function readWorkbook(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error(`Could not read ${file.name}.`));
    reader.onload = () => {
      try {
        const workbook = XLSX.read(reader.result, { type: "array", cellDates: true });
        if (!workbook.SheetNames.length) throw new Error(`${file.name} does not contain a worksheet.`);
        resolve({ workbook, fileName: file.name });
      } catch (error) {
        reject(new Error(`Could not parse ${file.name}: ${error.message}`));
      }
    };
    reader.readAsArrayBuffer(file);
  });
}

function sheetRows(workbook, sheetName) {
  return XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], {
    header: 1, raw: true, defval: null, blankrows: true
  });
}

function parseMonthLabel(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return { month: value.getMonth(), year: value.getFullYear() };
  }
  const text = String(value == null ? "" : value).trim();
  const match = text.match(/\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\b(?:[\s,/-]*(20\d{2}))?/i);
  if (!match) return null;
  const prefix = match[1].slice(0, 3).toLowerCase();
  const month = MONTH_SHORT.findIndex((short) => short.toLowerCase() === prefix);
  return month < 0 ? null : { month, year: match[2] ? Number(match[2]) : null };
}

function detectYear(rows, fileName) {
  const years = [];
  for (const row of rows.slice(0, 18)) {
    for (const value of row) {
      const month = parseMonthLabel(value);
      if (month && month.year) years.push(month.year);
      const matches = String(value == null ? "" : value).match(/\b20\d{2}\b/g) || [];
      matches.forEach((year) => years.push(Number(year)));
    }
  }
  const fileYears = String(fileName).match(/\b20\d{2}\b/g) || [];
  fileYears.forEach((year) => years.push(Number(year)));
  return years.length ? years[0] : null;
}

function locateMonthColumns(rows, year, fileName) {
  let best = null;
  rows.forEach((row, rowIndex) => {
    const matches = [];
    row.forEach((value, colIndex) => {
      const parsed = parseMonthLabel(value);
      if (parsed) matches.push({ colIndex, month: parsed.month, year: parsed.year || year });
    });
    if (matches.length > (best ? best.matches.length : 0)) best = { rowIndex, matches };
  });
  if (!best || !best.matches.length) {
    const detected = year || detectYear(rows, fileName);
    if (!detected) throw new Error(`Could not find monthly columns or a year in ${fileName}. Use month headers such as "Jan 2026".`);
    throw new Error(`Could not identify month columns in ${fileName}. Use headers such as "Jan 2026", "Feb 2026".`);
  }
  const years = [...new Set(best.matches.map((entry) => entry.year).filter(Boolean))];
  if (years.length > 1) throw new Error(`${fileName} has month columns from multiple years (${years.join(", ")}). Use one year per P&L.`);
  const detectedYear = years[0] || year;
  if (!detectedYear) throw new Error(`The year is missing from the month headers and file name for ${fileName}.`);
  return { headerRow: best.rowIndex, monthColumns: best.matches, year: detectedYear };
}

function cellText(row) {
  return row.map((value) => String(value == null ? "" : value)).join(" ").replace(/\s+/g, " ").trim();
}

function accountRows(rows, accountCode) {
  const codePattern = new RegExp(`(^|[^0-9])${accountCode}([^0-9]|$)`);
  return rows.map((row, index) => ({ row, index, text: cellText(row) }))
    .filter((entry) => codePattern.test(entry.text));
}

function pickAccountValues(rows, accountCode, monthColumns, preferTotal) {
  const candidates = accountRows(rows, accountCode);
  if (!candidates.length) return null;
  const totalRows = candidates.filter((entry) => /\btotal\s+for\b/i.test(entry.text));
  const usable = preferTotal && totalRows.length ? totalRows : candidates;
  const selected = preferTotal
    ? usable[usable.length - 1]
    : usable[usable.length - 1];
  return monthColumns.map(({ colIndex }) => {
    const amount = parseAmount(selected.row[colIndex]);
    return amount == null ? 0 : amount;
  });
}

function parseProfitLoss(fileData, entity) {
  const sheetName = fileData.workbook.SheetNames[0];
  const rows = sheetRows(fileData.workbook, sheetName);
  const located = locateMonthColumns(rows, detectYear(rows, fileData.fileName), fileData.fileName);
  const selectedMonths = located.monthColumns;
  const feeAccount = entity === "hn" ? "90028" : "70061";
  const booked = pickAccountValues(rows, feeAccount, selectedMonths, true);
  const baseCodes = entity === "hn"
    ? (located.year <= 2025 ? ["50007"] : ["50054", "50058"])
    : ["40009", "50002", "50003", "60014"];
  const bases = selectedMonths.map((column) => {
    let total = 0;
    for (const code of baseCodes) {
      const values = pickAccountValues(rows, code, selectedMonths, true);
      if (!values) throw new Error(`${fileData.fileName}: required account ${code} is missing.`);
      total += values[selectedMonths.indexOf(column)];
    }
    return total;
  });

  const issues = [];
  const warnings = [];
  if (!booked) issues.push(`Booked MSO fee account ${feeAccount} was not found in ${fileData.fileName}.`);
  if (entity === "hn") {
    const knownCodes = new Set([
      "50001", "50003", "50004", "50005", "50007", "50008", "50009",
      "50010", "50013", "50050", "50051", "50052", "50053", "50054",
      "50055", "50056", "50057", "50058", "50059", "50060", "50061"
    ]);
    const seenWarnings = new Set();
    for (const row of rows) {
      const text = cellText(row);
      if (!text || /\btotal\s+for\b/i.test(text)) continue;
      const match = text.match(/\b(500\d{2})\b/);
      if (!match) continue;
      const code = match[1];
      if (knownCodes.has(code) || /\b340b\b/i.test(text) || !/revenue|income|non[\s-]?340b/i.test(text)) continue;
      if (seenWarnings.has(code)) continue;
      seenWarnings.add(code);
      warnings.push(`Unidentified HN revenue/income account ${code}: "${text}". Review whether it belongs in the fee base; it was not automatically included.`);
    }
  }
  const rate = entity === "hn" ? 0.05 : 0.29;
  const months = selectedMonths.map((column, index) => ({
    month: column.month,
    year: located.year,
    base: roundCents(bases[index]),
    rate,
    fee: roundCents(bases[index] * rate),
    booked: booked ? roundCents(booked[index]) : null
  }));
  months.forEach((entry) => { entry.difference = entry.booked == null ? null : roundCents(entry.fee - entry.booked); });
  return { entity, year: located.year, months, issues, warnings, sheetName };
}

const COLUMN_ALIASES = {
  id: ["qbid", "quickbooksid"],
  number: ["number", "billno", "invoiceno", "documentnumber"],
  date: ["billdate", "invoicedate", "date"],
  dueDate: ["duedate"],
  amount: ["categorylineamount", "productserviceamount", "amount"],
  rate: ["productservicerate", "rate"],
  balance: ["balance"],
  class: ["categoryclass", "productserviceclass", "class"],
  customer: ["customer", "customername"],
  paymentStatus: ["paymentstatus", "status"],
  linkedId: ["linkedtransactionid"],
  linkedType: ["linkedtransactiontype"],
  categoryAccount: ["categoryaccount", "account"],
  item: ["productservice", "productservicename", "item"],
  memo: ["memo", "description"]
};

function findTable(workbook, fileName, requiredKeys) {
  const sheetName = workbook.SheetNames[0];
  const rows = sheetRows(workbook, sheetName);
  let headerRow = -1;
  let columns = {};
  let bestScore = -1;
  for (let rowIndex = 0; rowIndex < Math.min(rows.length, 35); rowIndex += 1) {
    const candidate = {};
    rows[rowIndex].forEach((value, colIndex) => {
      const normalized = normalize(value);
      for (const [key, aliases] of Object.entries(COLUMN_ALIASES)) {
        if (aliases.includes(normalized) && candidate[key] == null) candidate[key] = colIndex;
      }
    });
    const score = Object.keys(candidate).length;
    if (requiredKeys.every((key) => candidate[key] != null) && score > bestScore) {
      headerRow = rowIndex;
      columns = candidate;
      bestScore = score;
    }
  }
  if (headerRow < 0) throw new Error(`${fileName}: required column headers were not found (${requiredKeys.join(", ")}).`);
  const records = [];
  for (let rowIndex = headerRow + 1; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex];
    if (!row || row.every((cell) => cell == null || cell === "")) continue;
    records.push({ row, rowIndex });
  }
  return { workbook, sheetName, sheet: workbook.Sheets[sheetName], rows, headerRow, columns, records, fileName };
}

function parseBills(fileData) {
  return findTable(fileData.workbook, fileData.fileName, ["number", "date", "dueDate", "amount", "categoryAccount"]);
}

function parseInvoices(fileData) {
  return findTable(fileData.workbook, fileData.fileName, ["number", "date", "amount", "rate", "balance", "class", "customer"]);
}

function isTargetCustomer(value, entity) {
  const text = String(value == null ? "" : value).toLowerCase();
  return entity === "hn" ? text.includes("healthnomic") : text.includes("sagebrush");
}

function isPaidInvoice(status, balance) {
  const paymentStatus = String(status == null ? "" : status).toLowerCase();
  return (paymentStatus.includes("paid") && !paymentStatus.includes("unpaid")) || (balance != null && balance <= 0);
}

function dateMonthYear(value) {
  const date = parseDate(value);
  return date ? { month: date.getMonth(), year: date.getFullYear(), date } : null;
}

function setCell(sheet, rowIndex, colIndex, value) {
  const address = XLSX.utils.encode_cell({ r: rowIndex, c: colIndex });
  const prior = sheet[address] || {};
  const type = value instanceof Date ? "d" : typeof value === "number" ? "n" : "s";
  sheet[address] = { ...prior, t: type, v: value };
  if (sheet["!ref"]) {
    const range = XLSX.utils.decode_range(sheet["!ref"]);
    if (rowIndex > range.e.r) range.e.r = rowIndex;
    if (colIndex > range.e.c) range.e.c = colIndex;
    sheet["!ref"] = XLSX.utils.encode_range(range);
  }
}

function rowValue(record, table, column) {
  const index = table.columns[column];
  return index == null ? null : record.row[index];
}

function setRecordValue(table, record, column, value) {
  const index = table.columns[column];
  if (index == null) return;
  record.row[index] = value;
  setCell(table.sheet, record.rowIndex, index, value);
}

function cellToExcel(value, column) {
  if (column === "date" || column === "dueDate") {
    const date = parseDate(value);
    return date || value || "";
  }
  return value == null ? "" : value;
}

function formatDocumentNumber(month, year) {
  return `MSOFEE${MONTH_SHORT[month]}${year}`;
}

function lastDay(year, month) {
  return new Date(year, month + 1, 0);
}

function rowForAppend(table) {
  const clone = table.records.length
    ? table.records[table.records.length - 1].row.slice()
    : (table.rows[table.headerRow] || []).map(() => null);
  return clone;
}

function appendTableRecord(table, row, values, fieldsToClear) {
  fieldsToClear.forEach((key) => {
    const index = table.columns[key];
    if (index != null) row[index] = "";
  });
  Object.entries(values).forEach(([key, value]) => {
    const index = table.columns[key];
    if (index != null) row[index] = value;
  });
  const rowIndex = Math.max(table.rows.length, table.headerRow + 1);
  table.rows[rowIndex] = row;
  row.forEach((value, colIndex) => {
    if (value !== null && value !== undefined && value !== "") setCell(table.sheet, rowIndex, colIndex, cellToExcel(value, Object.keys(table.columns).find((key) => table.columns[key] === colIndex)));
  });
  const record = { row, rowIndex };
  table.records.push(record);
  return record;
}

function clearPaymentFields(table, row) {
  const headers = table.rows[table.headerRow] || [];
  headers.forEach((value, index) => {
    const header = normalize(value);
    if (/^qbid$/.test(header) || /linkedtransactionid|linkedtransactiontype/.test(header) || /payment|balance/.test(header)) row[index] = "";
  });
  for (const key of ["id", "linkedId", "linkedType"]) {
    const index = table.columns[key];
    if (index != null) row[index] = "";
  }
}

function documentMonth(record, table, year) {
  const parsed = dateMonthYear(rowValue(record, table, "date"));
  return parsed && parsed.year === year ? parsed.month : null;
}

function detectDuplicateNumbers(table, fileLabel, flags) {
  const seen = new Map();
  for (const record of table.records) {
    const number = String(rowValue(record, table, "number") || "").trim();
    if (!number) continue;
    const key = number.toLowerCase();
    if (seen.has(key)) flags.push({ type: "warning", text: `${fileLabel}: duplicate document number "${number}" appears on multiple rows.` });
    else seen.set(key, true);
    const encodedMonth = number.match(/MSOFEE(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)(20\d{2})/i);
    const documentDate = dateMonthYear(rowValue(record, table, "date"));
    if (encodedMonth && documentDate) {
      const monthIndex = MONTH_SHORT.indexOf(encodedMonth[1].toUpperCase());
      if (monthIndex !== documentDate.month || Number(encodedMonth[2]) !== documentDate.year) {
        flags.push({ type: "warning", text: `${fileLabel}: document number "${number}" appears to encode a different month/year than its document date. The date was used for fee matching.` });
      }
    }
  }
}

function correctionSummary(table, pnl, entity, type, addMissing) {
  const changes = [];
  const flags = [];
  const targetMonths = pnl.months;
  const targetByMonth = new Map(targetMonths.map((entry) => [entry.month, entry]));
  const entityLabel = entity === "hn" ? "HN" : "SBH";
  const customer = entity === "hn" ? "healthnomic" : "sagebrush";
  const rowsByMonth = new Map();

  for (const record of table.records) {
    if (type === "invoice" && !isTargetCustomer(rowValue(record, table, "customer"), entity)) continue;
    const monthIndex = documentMonth(record, table, pnl.year);
    if (monthIndex == null || !targetByMonth.has(monthIndex)) continue;
    if (!rowsByMonth.has(monthIndex)) rowsByMonth.set(monthIndex, []);
    rowsByMonth.get(monthIndex).push(record);
  }

  for (const month of targetMonths) {
    let records = rowsByMonth.get(month.month) || [];
    if (!records.length && addMissing) {
      const date = lastDay(month.year, month.month);
      const common = { number: formatDocumentNumber(month.month, month.year), date };
      if (type === "bill") {
        const newRow = rowForAppend(table);
        clearPaymentFields(table, newRow);
        appendTableRecord(table, newRow, {
          ...common,
          dueDate: date,
          amount: month.fee,
          categoryAccount: entity === "hn" ? "90028 MSO Fee" : "70061 MSO Fee",
          memo: "Monthly MSO Fee"
        }, ["id", "linkedId", "linkedType"]);
      } else {
        const newRow = rowForAppend(table);
        clearPaymentFields(table, newRow);
        const invoiceNumber = `${common.number}-${entity.toUpperCase()}`;
        appendTableRecord(table, newRow, {
          ...common,
          number: invoiceNumber,
          customer: entity === "hn" ? "HEALTHNOMIC PARTNER" : "SAGEBRUSH HEALTHCARE",
          rate: month.fee,
          amount: month.fee,
          balance: month.fee,
          class: stripClassParent(rowValue({ row: newRow }, table, "class"))
        }, ["id", "linkedId", "linkedType"]);
      }
      records = table.records.slice(-1);
      rowsByMonth.set(month.month, records);
      changes.push({ document: rowValue(records[0], table, "number"), oldAmount: null, newAmount: month.fee, change: month.fee, fields: "Added", entity: entityLabel, month: month.month, added: true });
      continue;
    }

    for (const record of records) {
      const rawAmount = rowValue(record, table, "amount");
      const isBlankAmount = rawAmount == null || String(rawAmount).trim() === "";
      const parsedAmount = parseAmount(rawAmount);
      const oldAmount = isBlankAmount ? 0 : parsedAmount;
      if (!isBlankAmount && oldAmount == null) {
        flags.push({ type: "error", text: `${entityLabel} ${type} ${rowValue(record, table, "number") || "(no number)"} has an unreadable amount and was not corrected.` });
        continue;
      }
      const delta = roundCents(month.fee - oldAmount);
      const changedFields = [];
      if (type === "bill") {
        if (Math.abs(delta) > 0.0001) changedFields.push("Category Line Amount");
        setRecordValue(table, record, "amount", month.fee);
      } else {
        const oldBalance = parseAmount(rowValue(record, table, "balance"));
        const paymentStatus = rowValue(record, table, "paymentStatus");
        const paid = isPaidInvoice(paymentStatus, oldBalance);
        const oldRate = parseAmount(rowValue(record, table, "rate"));
        const oldClass = rowValue(record, table, "class");
        const newClass = stripClassParent(oldClass);
        if (oldRate == null || Math.abs(oldRate - month.fee) > 0.0001) changedFields.push("Product/Service Rate");
        if (Math.abs(delta) > 0.0001) changedFields.push("Product/Service Amount");
        if (!paid && (oldBalance == null || Math.abs(oldBalance - month.fee) > 0.0001)) changedFields.push("Balance");
        if (oldClass != null && oldClass !== newClass) changedFields.push("Class");
        setRecordValue(table, record, "rate", month.fee);
        setRecordValue(table, record, "amount", month.fee);
        if (!paid) setRecordValue(table, record, "balance", month.fee);
        if (oldClass != null) setRecordValue(table, record, "class", newClass);
      }
      if (changedFields.length) {
        const document = rowValue(record, table, "number") || "(no number)";
        const paid = type === "invoice" && isPaidInvoice(rowValue(record, table, "paymentStatus"), parseAmount(rowValue(record, table, "balance")));
        changes.push({ document, oldAmount, newAmount: month.fee, change: delta, fields: changedFields.join(", "), entity: entityLabel, month: month.month, paid, linkedId: rowValue(record, table, "linkedId") });
        if (type === "bill" && delta !== 0 && rowValue(record, table, "linkedId")) {
          flags.push({
            type: "warning",
            text: `${entityLabel} bill ${document} is linked to payment ${rowValue(record, table, "linkedId")}. Amount ${delta < 0 ? "decreased by " + money(Math.abs(delta)) + ", potentially leaving an unapplied credit" : "increased by " + money(delta) + ", potentially leaving an open balance"}.`
          });
        }
        if (type === "invoice" && delta !== 0 && changes[changes.length - 1].paid) {
          const paymentId = rowValue(record, table, "linkedId");
          flags.push({ type: "warning", text: `${entityLabel} paid invoice ${document} changed by ${money(delta)}${paymentId ? ` (payment ${paymentId})` : ""}. Review its payment link/balance before re-importing.` });
        }
      }
    }
  }

  if (type === "bill" || entity === "hn") {
    detectDuplicateNumbers(table, `${entityLabel} ${type === "bill" ? "bills" : "BMM invoices"}`, flags);
  }
  return { table, entity, type, changes, flags, rowsByMonth, customer };
}

function stripClassParent(value) {
  if (value == null) return value;
  return String(value).split(":").pop().trim();
}

function updateCalculatedWorkbook(hn, sbh) {
  const workbook = XLSX.utils.book_new();
  [hn, sbh].forEach((pnl) => {
    const rows = [["Month", "Base", "Rate", "Calculated Fee", "Booked", "Difference"]];
    pnl.months.forEach((month, index) => {
      const rowNumber = index + 2;
      rows.push([
        `${MONTHS[month.month]} ${month.year}`,
        month.base,
        month.rate,
        { t: "n", f: `ROUND(B${rowNumber}*C${rowNumber},2)`, v: month.fee },
        month.booked == null ? "" : month.booked,
        month.booked == null ? "" : { t: "n", f: `D${rowNumber}-E${rowNumber}`, v: month.difference }
      ]);
    });
    const totalRow = rows.length + 1;
    rows.push([
      "Total",
      { t: "n", f: `SUM(B2:B${totalRow - 1})`, v: totalFor(pnl, "base") },
      "",
      { t: "n", f: `SUM(D2:D${totalRow - 1})`, v: totalFor(pnl, "fee") },
      { t: "n", f: `SUM(E2:E${totalRow - 1})`, v: totalFor(pnl, "booked") },
      { t: "n", f: `SUM(F2:F${totalRow - 1})`, v: totalFor(pnl, "difference") }
    ]);
    const sheet = XLSX.utils.aoa_to_sheet(rows);
    sheet["!cols"] = [{ wch: 19 }, { wch: 18 }, { wch: 12 }, { wch: 20 }, { wch: 18 }, { wch: 18 }];
    for (let rowIndex = 1; rowIndex < rows.length; rowIndex += 1) {
      for (const colIndex of [1, 3, 4, 5]) {
        const cell = sheet[XLSX.utils.encode_cell({ r: rowIndex, c: colIndex })];
        if (cell && typeof cell === "object") cell.z = "$#,##0.00;[Red]($#,##0.00)";
      }
      const rateCell = sheet[XLSX.utils.encode_cell({ r: rowIndex, c: 2 })];
      if (rateCell && typeof rateCell === "object") rateCell.z = "0%";
    }
    XLSX.utils.book_append_sheet(workbook, sheet, pnl.entity === "hn" ? "HN" : "SBH");
  });
  return workbook;
}

function totalFor(pnl, key) {
  return roundCents(pnl.months.reduce((sum, month) => sum + (month[key] || 0), 0));
}

function runWorkflow() {
  const status = $("#status-message");
  status.className = "status-message";
  status.textContent = "";
  try {
    const hn = parseProfitLoss(state.files["hn-pl"], "hn");
    const sbh = parseProfitLoss(state.files["sbh-pl"], "sbh");
    if (hn.year !== sbh.year) throw new Error(`P&L year mismatch: HN is ${hn.year} and SBH is ${sbh.year}. Confirm the intended year before calculating.`);
    const selected = [...document.querySelectorAll(".month-option input:checked")].map((input) => Number(input.value));
    if (!selected.length) throw new Error("Select at least one month.");
    hn.months = hn.months.filter((month) => selected.includes(month.month));
    sbh.months = sbh.months.filter((month) => selected.includes(month.month));
    if (!hn.months.length || !sbh.months.length) throw new Error(`No selected month columns were found in the ${hn.year} P&Ls.`);
    const allIssues = [...sbh.issues];
    if (allIssues.length) throw new Error(allIssues.join(" "));

    const hnBills = parseBills(state.files["hn-bills"]);
    const sbhBills = parseBills(state.files["sbh-bills"]);
    const invoices = parseInvoices(state.files["bmm-invoices"]);
    const addMissing = $("#add-missing").checked;
    const outputs = [
      correctionSummary(hnBills, hn, "hn", "bill", addMissing),
      correctionSummary(sbhBills, sbh, "sbh", "bill", addMissing),
      correctionSummary(invoices, hn, "hn", "invoice", addMissing),
      correctionSummary(invoices, sbh, "sbh", "invoice", addMissing)
    ];
    const flags = [...outputs.flatMap((output) => output.flags)];
    if (hn.warnings && hn.warnings.length) {
      hn.warnings.forEach((warning) => flags.push({ type: "warning", text: warning }));
    }
    if (hn.issues && hn.issues.length) {
      hn.issues.forEach((issue) => flags.push({ type: "warning", text: issue }));
    }
    compareBillInvoiceMonths(outputs, hn, sbh, flags);
    state.result = { hn, sbh, outputs, flags, calculationWorkbook: updateCalculatedWorkbook(hn, sbh), year: hn.year };
    renderResults(state.result);
    status.className = "status-message success";
    status.textContent = "Calculation complete. Review every flag and download the files you need.";
    $("#results").hidden = false;
    $("#results").scrollIntoView({ behavior: "smooth", block: "start" });
  } catch (error) {
    status.className = "status-message error";
    status.textContent = error.message;
  }
}

function compareBillInvoiceMonths(outputs, hn, sbh, flags) {
  for (const entity of ["hn", "sbh"]) {
    const bill = outputs.find((output) => output.entity === entity && output.type === "bill");
    const invoice = outputs.find((output) => output.entity === entity && output.type === "invoice");
    const pnl = entity === "hn" ? hn : sbh;
    for (const month of pnl.months) {
      const billRows = bill.rowsByMonth.get(month.month) || [];
      const invoiceRows = invoice.rowsByMonth.get(month.month) || [];
      if (!billRows.length || !invoiceRows.length) {
        flags.push({ type: "error", text: `${entity.toUpperCase()} ${MONTHS[month.month]}: bill or BMM invoice is missing. Add the missing row or resolve the file before returning it.` });
      }
      if (billRows.length > 1 || invoiceRows.length > 1) {
        flags.push({ type: "warning", text: `${entity.toUpperCase()} ${MONTHS[month.month]}: multiple bills or invoices are dated in this month. Verify duplicates; document numbers do not determine the fee month.` });
      }
      const mismatchedRows = [...billRows, ...invoiceRows].filter((record) => {
        const table = billRows.includes(record) ? bill.table : invoice.table;
        const amount = parseAmount(rowValue(record, table, "amount"));
        return amount == null || Math.abs(amount - month.fee) > 0.005;
      });
      if (mismatchedRows.length) {
        flags.push({ type: "error", text: `${entity.toUpperCase()} ${MONTHS[month.month]}: one or more bill/invoice amounts do not match the calculated fee of ${money(month.fee)}.` });
      }
      if (month.booked === 0 && month.fee !== 0) {
        flags.push({ type: "warning", text: `${entity.toUpperCase()} ${MONTHS[month.month]}: no MSO fee was booked. Amount to book: ${money(month.fee)}${billRows.length && invoiceRows.length ? "." : "; missing bill/invoice rows were added when enabled."}` });
      }
    }
  }
}

function renderResults(result) {
  const totalFees = roundCents(totalFor(result.hn, "fee") + totalFor(result.sbh, "fee"));
  const totalBooked = roundCents(totalFor(result.hn, "booked") + totalFor(result.sbh, "booked"));
  const difference = roundCents(totalFees - totalBooked);
  $("#summary-grid").innerHTML = [
    ["Period", `${MONTHS[result.hn.months[0].month].slice(0, 3)}–${MONTHS[result.hn.months[result.hn.months.length - 1].month].slice(0, 3)} ${result.year}`],
    ["Calculated fees · both entities", money(totalFees)],
    ["Net difference vs. booked", money(difference)]
  ].map(([label, value]) => `<div class="summary-card"><span>${escapeHtml(label)}</span><strong>${escapeHtml(value)}</strong></div>`).join("");

  $("#fee-tables").innerHTML = [result.hn, result.sbh].map((pnl) => {
    const rows = pnl.months.map((month) => `<tr>
      <td>${MONTHS[month.month]}</td><td class="numeric">${money(month.base)}</td>
      <td class="numeric">${(month.rate * 100).toFixed(0)}%</td><td class="numeric">${money(month.fee)}</td>
      <td class="numeric">${month.booked == null ? "—" : money(month.booked)}</td>
      <td class="numeric">${month.difference == null ? "—" : money(month.difference)}</td>
    </tr>`).join("");
    const total = `<tr class="total-row"><td>Total</td><td class="numeric">${money(totalFor(pnl, "base"))}</td><td></td><td class="numeric">${money(totalFor(pnl, "fee"))}</td><td class="numeric">${money(totalFor(pnl, "booked"))}</td><td class="numeric">${money(totalFor(pnl, "difference"))}</td></tr>`;
    return `<div class="payer-table-wrap"><p class="payer-table-title">${pnl.entity === "hn" ? "HN · Healthnomic Partners LLC" : "SBH · Sagebrush Health"}</p><div class="table-wrap"><table><thead><tr><th>Month</th><th class="numeric">Base</th><th class="numeric">Rate</th><th class="numeric">Fee</th><th class="numeric">Booked</th><th class="numeric">Difference</th></tr></thead><tbody>${rows}${total}</tbody></table></div></div>`;
  }).join("");

  const displayOutputs = [
    ...result.outputs.filter((output) => output.type === "bill"),
    {
      table: result.outputs.find((output) => output.type === "invoice").table,
      entity: "bmm",
      type: "invoice",
      changes: result.outputs.filter((output) => output.type === "invoice").flatMap((output) => output.changes)
    }
  ];
  $("#file-changes").innerHTML = displayOutputs.map((output, index) => {
    const name = output.table.fileName;
    const net = roundCents(output.changes.reduce((sum, item) => sum + item.change, 0));
    const typeLabel = output.type === "bill" ? `${output.entity.toUpperCase()} bill export` : "BMM invoice export";
    return `<tr><td>${escapeHtml(name)}<div class="change-list">${typeLabel}</div></td>
      <td>${output.changes.length} ${output.changes.length === 1 ? "row" : "rows"}</td>
      <td>${money(net)}</td><td><button class="download-link" type="button" data-output="${index}">Download .xlsx</button></td></tr>`;
  }).join("");
  $("#file-changes").querySelectorAll("[data-output]").forEach((button) => {
    button.addEventListener("click", () => downloadOutput(displayOutputs[Number(button.dataset.output)]));
  });
  $("#document-changes").innerHTML = displayOutputs.map((output) => {
    const fileName = output.table.fileName;
    const rows = output.changes.map((change) => `<tr><td>${escapeHtml(fileName)}</td><td>${MONTHS[change.month]}</td>
      <td>${escapeHtml(change.document)}</td><td>${escapeHtml(change.fields)}</td><td class="numeric">${change.oldAmount == null ? "—" : money(change.oldAmount)}</td>
      <td class="numeric">${money(change.newAmount)}</td><td class="numeric">${money(change.change)}</td></tr>`).join("");
    const total = roundCents(output.changes.reduce((sum, change) => sum + change.change, 0));
    const totalRow = `<tr class="total-row"><td>${escapeHtml(fileName)}</td><td colspan="5">Net change</td><td class="numeric">${money(total)}</td></tr>`;
    return rows + totalRow;
  }).join("");

  const flags = result.flags;
  $("#flags-list").innerHTML = flags.length
    ? flags.map((flag) => `<div class="flag ${flag.type === "error" ? "error" : ""}"><span class="flag-icon">${flag.type === "error" ? "!" : "i"}</span><span>${escapeHtml(flag.text)}</span></div>`).join("")
    : `<div class="flag ok"><span class="flag-icon">✓</span><span>Required monthly bill and invoice rows were found. No automated check flags were detected; review exported files before returning them.</span></div>`;
}

function downloadOutput(output) {
  const workbook = output.table.workbook;
  const original = output.table.fileName.replace(/\.(xlsx|xls|csv)$/i, "");
  const suffix = " (revised).xlsx";
  XLSX.writeFile(workbook, `${original}${suffix}`, { bookType: "xlsx", cellDates: true });
}

function downloadCalculation() {
  if (!state.result) return;
  XLSX.writeFile(state.result.calculationWorkbook, `MSO Fee Calculation ${state.result.year}.xlsx`, { bookType: "xlsx" });
}

function buildMonths() {
  $("#month-grid").innerHTML = MONTHS.map((month, index) => `<label class="month-option"><input type="checkbox" value="${index}" checked><span>${month.slice(0, 3)}</span></label>`).join("");
}

function updateRunButton() {
  $("#run-button").disabled = !INPUT_IDS.every((id) => state.files[id]);
  const years = ["hn-pl", "sbh-pl"].map((id) => {
    const data = state.files[id];
    if (!data) return null;
    try { return detectYear(sheetRows(data.workbook, data.workbook.SheetNames[0]), data.fileName); }
    catch (_) { return null; }
  });
  const yearText = years[0] && years[1]
    ? (years[0] === years[1] ? `P&L year: ${years[0]}` : `Year mismatch: HN ${years[0]} · SBH ${years[1]}`)
    : years[0] || years[1] ? `Detected P&L year: ${years[0] || years[1]}` : "Year detected after P&Ls load";
  $("#detected-year").textContent = yearText;
}

function init() {
  buildMonths();
  INPUT_IDS.forEach((id) => {
    $(`#${id}`).addEventListener("change", async (event) => {
      const file = event.target.files && event.target.files[0];
      if (!file) return;
      const nameElement = $(`#${id}-name`);
      nameElement.textContent = "Reading file…";
      nameElement.classList.remove("is-loaded");
      try {
        state.files[id] = await readWorkbook(file);
        nameElement.textContent = file.name;
        nameElement.classList.add("is-loaded");
        $("#status-message").textContent = "";
      } catch (error) {
        delete state.files[id];
        nameElement.textContent = "Choose a file";
        $("#status-message").className = "status-message error";
        $("#status-message").textContent = error.message;
      }
      updateRunButton();
    });
  });
  $("#select-all").addEventListener("click", () => {
    document.querySelectorAll(".month-option input").forEach((input) => { input.checked = true; });
  });
  $("#clear-months").addEventListener("click", () => {
    document.querySelectorAll(".month-option input").forEach((input) => { input.checked = false; });
  });
  $("#run-button").addEventListener("click", runWorkflow);
  $("#download-calc").addEventListener("click", downloadCalculation);
}

document.addEventListener("DOMContentLoaded", init);
/* ADDITIONAL SUPPORT FOR SIMPLIFIED QB REPORTS */

(() => {
  // Additional column aliases
  COLUMN_ALIASES.number.push("num", "transactionnumber");
  COLUMN_ALIASES.customer.push("name");
  COLUMN_ALIASES.balance.push("openbalance");
  COLUMN_ALIASES.categoryAccount.push("category");
  COLUMN_ALIASES.transactionType = ["transactiontype"];

  // Preserve existing functions
  const originalParseInvoices = parseInvoices;
  const originalParseBills = parseBills;
  const originalCorrectionSummary = correctionSummary;
  const originalDownloadOutput = downloadOutput;

  function prepareReport(table, type) {
    table.reportOnly = true;

    // Process only MSO fee transactions
    table.records = table.records.filter(record => {
      const fields = ["number", "memo", "item", "categoryAccount"];
      const isMSO = fields.some(key => {
        const value = normalize(rowValue(record, table, key));
        return value.includes("msofee");
      });

      const transactionType = normalize(
        rowValue(record, table, "transactionType")
      );

      return isMSO &&
        (!transactionType || transactionType === type);
    });

    return table;
  }

  // Support simplified invoice reports
  parseInvoices = function(fileData) {
    let table;

    try {
      table = originalParseInvoices(fileData);

      if (table.columns.id != null) return table;

    } catch (error) {
      table = findTable(
        fileData.workbook,
        fileData.fileName,
        ["number", "date", "amount", "customer"]
      );
    }

    return prepareReport(table, "invoice");
  };

  // Support simplified bill reports
  parseBills = function(fileData) {
    let table;

    try {
      table = originalParseBills(fileData);

      if (table.columns.id != null) return table;

    } catch (error) {
      table = findTable(
        fileData.workbook,
        fileData.fileName,
        ["number", "date", "amount"]
      );
    }

    return prepareReport(table, "bill");
  };

  // Preserve the original reconciliation process
  correctionSummary = function(
    table, pnl, entity, type, addMissing
  ) {
    const result = originalCorrectionSummary(
      table,
      pnl,
      entity,
      type,
      table.reportOnly ? false : addMissing
    );

    if (table.reportOnly) {
      result.flags.push({
        type: "warning",
        text: `${table.fileName}: Simplified report.
        Missing columns are optional. Results are for
        reconciliation only, not direct QB import.
        Missing transactions require a detailed export.
        Review all payment balances separately.`
      });

      // Do not report changes to nonexistent columns
      const optionalFields = {
        "Product/Service Rate": "rate",
        "Class": "class",
        "Balance": "balance"
      };

      result.changes.forEach(change => {
        change.fields = change.fields
          .split(", ")
          .filter(field =>
            !optionalFields[field] ||
            table.columns[optionalFields[field]] != null
          )
          .join(", ");
      });

      result.changes = result.changes.filter(
        change => change.fields
      );
    }

    return result;
  };

  // Clearly identify review-only workbooks
  downloadOutput = function(output) {
    if (!output.table.reportOnly) {
      return originalDownloadOutput(output);
    }

    const name = output.table.fileName
      .replace(/\.(xlsx|xls|csv)$/i, "");

    XLSX.writeFile(
      output.table.workbook,
      `${name} (Review Only).xlsx`
    );
  };

})();

//
/* ADDITIONAL SUPPORT FOR EXCEL FORMULAS */

(() => {
  const originalParseProfitLoss = parseProfitLoss;

  parseProfitLoss = function(fileData, entity) {
    const wb = fileData.workbook;
    const name = wb.SheetNames[0];
    const source = wb.Sheets[name];
    const sheet = { ...source };
    const cache = new Map();
    const active = new Set();

    function calculate(address) {
      address = address.replace(/\$/g, "").toUpperCase();

      if (cache.has(address)) return cache.get(address);

      if (active.has(address)) {
        throw new Error("Circular formula: " + address);
      }

      const cell = source[address];

      if (!cell || (cell.f == null && cell.v == null)) {
        return 0;
      }

      // Handle ordinary numerical values
      if (cell.f == null) {
        if (cell.t === "e" || !Number.isFinite(Number(cell.v))) {
          throw new Error("Invalid numeric cell: " + address);
        }

        return Number(cell.v);
      }

      active.add(address);

      try {
        const formula = cell.f
          .replace(/^=/, "")
          .replace(/\s/g, "");

        const tokens = formula.match(
          /\$?[A-Z]+\$?\d+|(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?|[()+*/-]/gi
        ) || [];

        if (tokens.join("") !== formula) {
          throw new Error("Unsupported formula: " + address);
        }

        let i = 0;

        function factor() {
          const t = tokens[i++];

          if (t === "+") return factor();
          if (t === "-") return -factor();

          if (t === "(") {
            const n = expression();

            if (tokens[i++] !== ")") {
              throw new Error("Invalid parentheses");
            }

            return n;
          }

          if (/^\$?[A-Z]+\$?\d+$/i.test(t || "")) {
            return calculate(t);
          }

          if (t !== undefined && Number.isFinite(Number(t))) {
            return Number(t);
          }

          throw new Error("Invalid formula: " + address);
        }

        function term() {
          let n = factor();

          while (tokens[i] === "*" || tokens[i] === "/") {
            const op = tokens[i++];
            const rhs = factor();

            n = op === "*" ? n * rhs : n / rhs;
          }

          return n;
        }

        function expression() {
          let n = term();

          while (tokens[i] === "+" || tokens[i] === "-") {
            const op = tokens[i++];
            const rhs = term();

            n = op === "+" ? n + rhs : n - rhs;
          }

          return n;
        }

        const value = expression();

        if (i !== tokens.length || !Number.isFinite(value)) {
          throw new Error("Invalid formula result: " + address);
        }

        cache.set(address, value);
        return value;

      } finally {
        active.delete(address);
      }
    }

    // Recalculate Excel formulas
    for (const [address, cell] of Object.entries(source)) {
      if (address.startsWith("!") || !cell || cell.f == null) {
        continue;
      }

      sheet[address] = {
        t: "n",
        v: calculate(address)
      };
    }

    // Run existing MSO calculation logic
    const result = originalParseProfitLoss({
      ...fileData,
      workbook: {
        ...wb,
        Sheets: {
          ...wb.Sheets,
          [name]: sheet
        }
      }
    }, entity);

    // Prevent incorrect zero-value corrections
    if (result.months.every(m => m.base === 0)) {
      throw new Error(
        fileData.fileName +
        ": All revenue bases are zero. Verify the P&L before continuing."
      );
    }

    return result;
  };
})();
