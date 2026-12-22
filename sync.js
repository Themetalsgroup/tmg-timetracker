// sync.js — push the offline outbox into the workbook and pull reference data.
import { CONFIG } from "./config.js";
import * as db from "./db.js";
import * as graph from "./graph.js";
import { getToken, signedInEmployee } from "./auth.js";
import { timeLogWrites, calendarWrites, rowIsOurs } from "./models.js";

// Excel's "=" comparison is case-insensitive, so Projects!M4's IF($D4="Active",...)
// matches "active" and "ACTIVE" too. Match that behaviour rather than being stricter
// than the workbook the list is mirroring.
const isActive = (status) => String(status ?? "").trim().toLowerCase() === "active";

// Pull the live Projects list (Name, Project #, Client) and cache it for offline use.
// Reads A:D so Status can be filtered — the app must show the same 12 projects the
// Time Log dropdown shows, not all 23. Anything not "Active" (Inactive, Dormant) is
// excluded here exactly as ActiveProjectList excludes it in the workbook.
export async function refreshProjects() {
  const token = await getToken();
  const projects = await graph.withWorkbook(token, async (id) => {
    const rows = await graph.readRange(token, id, CONFIG.sheets.projects, "A4:L200");
    return rows
      .filter((r) => r[0] !== "" && r[0] != null && isActive(r[3]))
      .map((r) => ({ name: r[0], number: r[1] ?? "", client: r[2] ?? "", lump: r[11] === "Lump Sum" }));
  });
  await db.setCache("projects", projects);
  return projects;
}

// Pull the Task Type and Employee lists that drive the workbook's own dropdowns.
export async function refreshLists() {
  const token = await getToken();
  const lists = await graph.withWorkbook(token, async (id) => {
    const rows = await graph.readRange(token, id, CONFIG.sheets.lists, "A2:C200");
    const col = (i) => rows.map((r) => String(r[i] ?? "").trim()).filter(Boolean);
    return { taskTypes: col(0), employees: col(2) };
  });
  await db.setCache("lists", lists);
  return lists;
}

// Pull the Calendar (schedule) entries and cache them for the upcoming-30-days view.
export async function fetchUpcoming() {
  const token = await getToken();
  const items = await graph.withWorkbook(token, async (id) => {
    const rows = await graph.readRange(token, id, CONFIG.sheets.calendar, `A4:F${CONFIG.calendarMaxRow}`);
    return rows
      .map((r) => ({ date: r[0], day: r[1], project: r[2], client: r[3], task: r[4], notes: r[5] }))
      .filter((x) => x.date !== "" && x.date != null);
  });
  await db.setCache("calendar", items);
  return items;
}

// Flush queued entries. Each lands in the first empty row.
//
// Two people log into this workbook. If both phones sync in the same second they can both
// see the same row as empty, and the second write replaces the first. So after writing we
// wait a moment, read the rows back, and re-send any entry that got replaced. An entry
// only leaves the outbox once it has been seen in the workbook.
//
// The outbox is read INSIDE withWorkbook so that if a stale file id forces a retry, the
// second pass sees the current queue rather than a stale snapshot.
const SETTLE_MS = 2500;
const RESUME_MS = 10 * 60 * 1000;
const wait = (ms) => new Promise((r) => setTimeout(r, ms));

export async function flushOutbox(onProgress) {
  const token = await getToken();
  return graph.withWorkbook(token, async (id) => {
    let items = await db.allOutbox();
    const total = items.length;
    let done = 0;
    const finish = async (item) => {
      await db.deleteOutbox(item.id);
      done++;
      if (onProgress) onProgress(done, total);
    };
    for (let round = 0; items.length; round++) {
      if (round === 6) throw new Error("Tracker is busy - tap Retry");
      if (round) await wait(Math.random() * 4000); // let the other phone go first

      for (const item of items) {
        if (item.writtenRow) continue; // app closed after writing, before checking
        const isCal = item.kind === "calendar";
        const sheetName = isCal ? CONFIG.sheets.calendar : CONFIG.sheets.timeLog;
        const maxRow = isCal ? CONFIG.calendarMaxRow : CONFIG.timeLogMaxRow;
        // Entries queued by the version before Employee existed have no name on them.
        if (!isCal && !item.payload.employee) item.payload.employee = signedInEmployee();
        const row = await graph.firstEmptyRow(token, id, sheetName, "A", 4, maxRow);
        if (row == null) throw new Error(`${sheetName} is full. Extend it on the computer.`);
        const writes = isCal ? calendarWrites(row, item.payload) : timeLogWrites(row, item.payload);
        for (const w of writes) await graph.writeRange(token, id, sheetName, w.range, w.values);
        item.writtenRow = row;
        item.writtenAt = Date.now();
        await db.putOutbox(item);
      }

      await wait(SETTLE_MS);
      const lost = [];
      for (const item of items) {
        // Written long ago: the row may have been sorted or edited since. Don't duplicate it.
        if (Date.now() - item.writtenAt > RESUME_MS) { await finish(item); continue; }
        const isCal = item.kind === "calendar";
        const r = item.writtenRow;
        const [v] = await graph.readRange(token, id,
          isCal ? CONFIG.sheets.calendar : CONFIG.sheets.timeLog, `A${r}:${isCal ? "F" : "U"}${r}`);
        if (rowIsOurs(item.kind, v, item.payload)) { await finish(item); continue; }
        delete item.writtenRow;
        delete item.writtenAt;
        await db.putOutbox(item);
        lost.push(item);
      }
      items = lost;
    }
    return { done, total };
  });
}

// Most recent Time Log rows for the Status tab (read a small window near the end).
export async function recentTimeLog(limit = 20) {
  const token = await getToken();
  return graph.withWorkbook(token, async (id) => {
    const firstEmpty = await graph.firstEmptyRow(token, id, CONFIG.sheets.timeLog, "A", 4, CONFIG.timeLogMaxRow);
    const lastData = firstEmpty == null ? CONFIG.timeLogMaxRow : firstEmpty - 1;
    if (lastData < 4) return [];
    const start = Math.max(4, lastData - limit + 1);
    const rows = await graph.readRange(token, id, CONFIG.sheets.timeLog, `A${start}:U${lastData}`);
    return rows
      .map((r, i) => ({
        row: start + i,
        date: r[0], project: r[1], client: r[2], task: r[3], hours: r[4],
        billable: r[5], reportSubmitted: r[13], invoice: r[17], employee: r[20],
      }))
      .filter((x) => x.date !== "" && x.date != null)
      .reverse();
  });
}

export async function setBillable(rowNum, yes) {
  const token = await getToken();
  return graph.withWorkbook(token, (id) =>
    graph.writeRange(token, id, CONFIG.sheets.timeLog, `F${rowNum}`, [[yes ? "Y" : "N"]]));
}

export async function setReportSubmitted(rowNum, yes) {
  const token = await getToken();
  return graph.withWorkbook(token, (id) =>
    graph.writeRange(token, id, CONFIG.sheets.timeLog, `N${rowNum}`, [[yes ? "Yes" : "No"]]));
}
