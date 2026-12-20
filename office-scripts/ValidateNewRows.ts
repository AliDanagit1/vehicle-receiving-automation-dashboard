/**
 * OPTIONAL OFFICE SCRIPT - Vehicle Receiving quick pre-check
 * ---------------------------------------------------------------------------------------------
 * The project does NOT depend on this script. The authoritative validation is the Power Query
 * workflow in /power-query. This script is a convenience for staff who type or paste new rows
 * directly into the table on the Raw_Data sheet and want instant feedback before the next refresh.
 *
 * What it does (only for rows whose "Updated_At" cell is empty, i.e. NEW rows):
 *   1. Checks: VIN (17 chars, A-Z/0-9 without I,O,Q), supplier, receiving date (valid, not in the
 *      future), PO number (PO-<digits>), vehicle model and cost (number > 0) - all required.
 *   2. Flags a VIN + receiving date that already appears earlier in the table (duplicate).
 *   3. Writes "OK" or a list of issues into a "Quick_Check" column and stamps "Updated_At".
 *
 * What it deliberately does NOT do: look up suppliers or purchase orders (Power Query does that).
 *
 * Setup: see README_OFFICE_SCRIPT.md in this folder.
 */

const SHEET_NAME = "Raw_Data";
const CHECK_COLUMN = "Quick_Check";
const STAMP_COLUMN = "Updated_At";
const RECHECK_ALL = false; // set to true to re-validate every row, not just new ones

type Cell = string | number | boolean;

// Accepted header names (lower-case, letters/digits only) for each field.
const FIELD_HEADERS: { [field: string]: string[] } = {
  vin: ["vin"],
  supplier: ["suppliername", "supplier"],
  date: ["receivingdate"],
  po: ["ponumber", "po"],
  model: ["vehiclemodel", "model"],
  cost: ["unitcostusd", "cost"],
};

const VIN_PATTERN = /^[A-HJ-NPR-Z0-9]{17}$/;

function normalizeHeader(h: Cell): string {
  return String(h).toLowerCase().replace(/[^a-z0-9]/g, "");
}

function cleanText(v: Cell | undefined): string {
  if (v === undefined || v === null) return "";
  return String(v).replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim();
}

function normalizePO(v: Cell | undefined): string {
  const packed = cleanText(v).replace(/[ \-#_.]/g, "").toUpperCase();
  if (packed.length > 2 && packed.startsWith("PO") && /^\d+$/.test(packed.substring(2))) {
    return "PO-" + packed.substring(2);
  }
  return packed;
}

/** Returns a UTC-midnight Date, or null if the value is not a real calendar date. */
function parseDate(v: Cell | undefined): Date | null {
  if (typeof v === "number") {
    // Excel serial date (1900 system)
    const d = new Date(Math.round((v - 25569) * 86400 * 1000));
    return isNaN(d.getTime()) ? null : d;
  }
  const t = cleanText(v);
  let y = 0, m = 0, d = 0;
  let match = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(t);
  if (match) { y = +match[1]; m = +match[2]; d = +match[3]; }
  else {
    match = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(t); // MM/DD/YYYY
    if (!match) return null;
    m = +match[1]; d = +match[2]; y = +match[3];
  }
  const date = new Date(Date.UTC(y, m - 1, d));
  const real = date.getUTCFullYear() === y && date.getUTCMonth() === m - 1 && date.getUTCDate() === d;
  return real ? date : null;
}

function parseCost(v: Cell | undefined): number | null {
  if (typeof v === "number") return v;
  const t = cleanText(v).toUpperCase().replace(/USD/g, "").replace(/[$, ]/g, "");
  if (t === "") return null;
  const n = Number(t);
  return isNaN(n) ? null : n;
}

function isoDate(d: Date): string {
  return d.toISOString().substring(0, 10);
}

function validateRow(
  get: (field: string) => Cell | undefined,
  todayUtc: Date,
  seenKeys: { [key: string]: boolean }
): string[] {
  const issues: string[] = [];

  const vin = cleanText(get("vin")).replace(/ /g, "").toUpperCase();
  if (vin === "") issues.push("Missing VIN");
  else if (!VIN_PATTERN.test(vin)) issues.push("Invalid VIN format");

  if (cleanText(get("supplier")) === "") issues.push("Missing supplier");

  const rawDate = cleanText(get("date"));
  const date = parseDate(get("date"));
  if (rawDate === "" && typeof get("date") !== "number") issues.push("Missing receiving date");
  else if (date === null) issues.push("Invalid receiving date");
  else if (date.getTime() > todayUtc.getTime()) issues.push("Future receiving date");

  const po = normalizePO(get("po"));
  if (po === "") issues.push("Missing PO number");
  else if (!/^PO-\d+$/.test(po)) issues.push("Invalid PO format");

  if (cleanText(get("model")) === "") issues.push("Missing vehicle model");

  const rawCost = cleanText(get("cost"));
  const cost = parseCost(get("cost"));
  if (rawCost === "" && typeof get("cost") !== "number") issues.push("Missing cost");
  else if (cost === null || cost <= 0) issues.push("Invalid or negative cost");

  // duplicate = same (valid) VIN + same (valid) date as an earlier row
  if (VIN_PATTERN.test(vin) && date !== null) {
    const key = vin + "|" + isoDate(date);
    if (seenKeys[key]) issues.push("Duplicate VIN and date");
    seenKeys[key] = true;
  }
  return issues;
}

function timestamp(now: Date): string {
  const p = (n: number) => (n < 10 ? "0" + n : "" + n);
  return now.getFullYear() + "-" + p(now.getMonth() + 1) + "-" + p(now.getDate()) + " " +
         p(now.getHours()) + ":" + p(now.getMinutes()) + ":" + p(now.getSeconds());
}

function main(workbook: ExcelScript.Workbook) {
  const sheet = workbook.getWorksheet(SHEET_NAME);
  if (!sheet) { console.log(`Sheet "${SHEET_NAME}" was not found.`); return; }
  const tables = sheet.getTables();
  if (tables.length === 0) { console.log(`No table found on ${SHEET_NAME}.`); return; }
  const table = tables[0];

  // make sure the two helper columns exist
  let headers = table.getHeaderRowRange().getValues()[0].map(normalizeHeader);
  for (const name of [CHECK_COLUMN, STAMP_COLUMN]) {
    if (headers.indexOf(normalizeHeader(name)) < 0) {
      table.addColumn(-1, null, name);
      headers = table.getHeaderRowRange().getValues()[0].map(normalizeHeader);
    }
  }

  // locate the input columns
  const idx: { [field: string]: number } = {};
  for (const field of Object.keys(FIELD_HEADERS)) {
    idx[field] = headers.findIndex((h) => FIELD_HEADERS[field].indexOf(h) >= 0);
    if (idx[field] < 0) {
      console.log(`Required column for "${field}" not found (expected one of: ${FIELD_HEADERS[field].join(", ")}).`);
      return;
    }
  }

  const body = table.getRangeBetweenHeaderAndTotal();
  const values = body.getValues();
  if (values.length === 0) { console.log("The table has no rows."); return; }
  const checkIdx = headers.indexOf(normalizeHeader(CHECK_COLUMN));
  const stampIdx = headers.indexOf(normalizeHeader(STAMP_COLUMN));

  const now = new Date();
  const todayUtc = new Date(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()));
  const stamp = timestamp(now);
  const seenKeys: { [key: string]: boolean } = {};
  const checkOut: Cell[][] = [];
  const stampOut: Cell[][] = [];
  let checked = 0, flagged = 0;

  values.forEach((row, i) => {
    const isNew = cleanText(row[stampIdx]) === "";
    const issues = validateRow((field) => row[idx[field]], todayUtc, seenKeys); // also registers keys of old rows
    if (isNew || RECHECK_ALL) {
      checkOut.push([issues.length === 0 ? "OK" : issues.join("; ")]);
      stampOut.push([stamp]);
      const fillColor = issues.length === 0 ? "#E2F2E2" : "#FDE7E7";
      table.getColumnByName(CHECK_COLUMN).getRangeBetweenHeaderAndTotal().getCell(i, 0).getFormat().getFill().setColor(fillColor);
      checked++;
      if (issues.length > 0) flagged++;
    } else {
      checkOut.push([row[checkIdx]]);
      stampOut.push([row[stampIdx]]);
    }
  });

  table.getColumnByName(CHECK_COLUMN).getRangeBetweenHeaderAndTotal().setValues(checkOut);
  table.getColumnByName(STAMP_COLUMN).getRangeBetweenHeaderAndTotal().setValues(stampOut);
  console.log(`Checked ${checked} row(s); ${flagged} with issues. Timestamp: ${stamp}`);
}
