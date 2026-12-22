// models.js — column mapping, value coercion, and the Excel write-plan builders.
// The app writes INPUT columns only; the workbook's pre-filled formulas
// (Time Log G/L/M/O/Q, Calendar B/D) compute the rest. Never write those cells.

import { CONFIG } from "./config.js";

// Excel 1900 date system: serial = whole days since 1899-12-30.
const EPOCH = Date.UTC(1899, 11, 30);

export function dateToSerial(isoDate) {
  const [y, m, d] = String(isoDate).split("-").map(Number);
  return Math.round((Date.UTC(y, m - 1, d) - EPOCH) / 86400000);
}
export function serialToISO(serial) {
  return new Date(EPOCH + Number(serial) * 86400000).toISOString().slice(0, 10);
}
export function todayISO() {
  const n = new Date();
  return `${n.getFullYear()}-${String(n.getMonth() + 1).padStart(2, "0")}-${String(n.getDate()).padStart(2, "0")}`;
}

const num = (v) => { const n = Number(v); return Number.isFinite(n) ? n : 0; };

// Replace smart punctuation so the workbook + QuickBooks stay plain ASCII.
export function clean(s) {
  if (s == null) return "";
  return String(s)
    .replace(/[‘’]/g, "'")
    .replace(/[“”]/g, '"')
    .replace(/[–—]/g, "-")
    .replace(/…/g, "...");
}

const isAdmin = (e) => e.project === CONFIG.adminProject || e.taskType === CONFIG.adminTask;

// Time Log PATCH for a given 1-based sheet row, as ONE request so two phones can never
// interleave halves of two entries on the same row. Graph ignores `null` cells, which is
// how the formulas (G/L/M/O/Q), R (Invoice #, blank = unbilled) and S/T are left alone.
export function timeLogWrites(row, e) {
  const _ = null;
  return [
    { range: `A${row}:V${row}`, values: [[
      dateToSerial(e.date), clean(e.project), clean(e.client), clean(e.taskType), num(e.hours),
      e.billable ? "Y" : "N", _,
      num(e.mileage), num(e.perDiemNights), clean(e.equipment), clean(e.notes),
      _, _, isAdmin(e) ? "N/A" : e.reportSubmitted ? "Yes" : "No",
      _, clean(e.wo), _, _, _, _, clean(e.employee),
      num(e.fee) > 0 ? num(e.fee) : "", // "" not null: clears a fee left by a phone we overwrote
    ]] },
  ];
}

// Did our entry survive on its row? (Another phone may have written the same row.)
// `v` is that row's values from column A.
export function rowIsOurs(kind, v, p) {
  if (!v || Number(v[0]) !== dateToSerial(p.date)) return false;
  if (kind === "calendar") return v[2] === clean(p.project) && v[4] === clean(p.task) && v[5] === clean(p.notes);
  return v[1] === clean(p.project) && v[3] === clean(p.taskType) && Number(v[4]) === num(p.hours) && v[20] === clean(p.employee);
}

// Calendar PATCH ops. Skips B (Day) and D (Client) — both formulas.
export function calendarWrites(row, c) {
  return [
    { range: `A${row}:F${row}`, values: [[
      dateToSerial(c.date), null, clean(c.project), null, clean(c.task), clean(c.notes),
    ]] },
  ];
}

export const maxRowFor = (sheet) =>
  sheet === CONFIG.sheets.calendar ? CONFIG.calendarMaxRow : CONFIG.timeLogMaxRow;
