// app.js — TMG Time Tracker. Offline capture + Microsoft 365 sync into the workbook.
import { CONFIG, isConfigured, SAMPLE_PROJECTS } from "./config.js";
import * as db from "./db.js";
import { todayISO, serialToISO, dateToSerial } from "./models.js";
import { initAuth, getAccount, signIn, signOut, signedInEmployee, redirectError } from "./auth.js";
import { flushOutbox, refreshProjects, refreshLists, recentTimeLog, setBillable, setReportSubmitted, fetchUpcoming } from "./sync.js";

const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
function el(tag, attrs = {}, ...kids) {
  const n = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (v == null) continue;
    if (k === "class") n.className = v;
    else if (k.startsWith("on") && typeof v === "function") n.addEventListener(k.slice(2), v);
    else n.setAttribute(k, v);
  }
  for (const kid of kids) if (kid != null) n.append(kid.nodeType ? kid : document.createTextNode(kid));
  return n;
}

let PROJECTS = [];
let LISTS = { taskTypes: CONFIG.taskTypes, employees: CONFIG.employees };
let PENDING = 0;
let AUTH_READY = false;
let SYNCING = false;
let SYNC_ERR = "";

async function boot() {
  PENDING = await db.countOutbox();
  PROJECTS = (await db.getCache("projects")) || (isConfigured() ? [] : SAMPLE_PROJECTS);
  LISTS = (await db.getCache("lists")) || LISTS;
  wireTabs();
  renderBanner();
  renderLog();
  renderSchedule();
  renderStatus();

  window.addEventListener("online", () => { renderBanner(); runSync(); });
  window.addEventListener("offline", renderBanner);
  document.addEventListener("visibilitychange", () => { if (!document.hidden) runSync(); });
  if ("serviceWorker" in navigator) {
    window.addEventListener("load", () => navigator.serviceWorker.register("sw.js").catch(() => {}));
  }

  if (isConfigured() && typeof msal !== "undefined") {
    try {
      await initAuth();
      AUTH_READY = true;
      renderBanner();
      setDefaultEmployee();
      // After a refused sign-in, wait for a tap. Retrying by itself would loop.
      if (redirectError) { SYNC_ERR = friendly(redirectError); renderBanner(); }
      else if (getAccount()) runSync(); // pull projects + flush anything queued
    } catch (e) {
      console.error("auth init failed", e);
      AUTH_READY = false;
      SYNC_ERR = "Sign-in unavailable";
      renderBanner();
    }
  }
}

function wireTabs() {
  $("#tabs").addEventListener("click", (e) => {
    const btn = e.target.closest(".tab");
    if (!btn) return;
    const view = btn.dataset.view;
    $$(".tab").forEach((t) => t.setAttribute("aria-current", String(t === btn)));
    for (const v of ["log", "schedule", "status"]) $(`#view-${v}`).hidden = v !== view;
    if (view === "status") loadStatus();
    if (view === "schedule") loadSchedule();
  });
}

// ---- sync banner + actions ----
function renderBanner() {
  const b = $("#banner");
  b.hidden = false;
  const account = AUTH_READY ? getAccount() : null;
  let msg, cls = "warn", action = null;
  if (!isConfigured()) msg = "Demo mode — Microsoft not set up";
  else if (!AUTH_READY && SYNC_ERR) { msg = SYNC_ERR; cls = "err"; }
  else if (!AUTH_READY) msg = navigator.onLine ? "Starting…" : "Offline — entries are saved on device";
  else if (!account) { msg = SYNC_ERR || "Not signed in"; action = { label: "Sign in", fn: doSignIn }; }
  else if (SYNCING) msg = "Syncing…";
  else if (SYNC_ERR) { msg = SYNC_ERR; cls = "err"; if (navigator.onLine) action = { label: "Retry", fn: doSync }; }
  else if (!navigator.onLine) msg = PENDING ? `Offline · ${PENDING} waiting` : "Offline — saved on device";
  else if (PENDING) { msg = `${PENDING} waiting to sync`; action = { label: "Sync now", fn: doSync }; }
  else { msg = "All synced"; cls = "ok"; }
  b.className = `banner ${cls}`;
  b.replaceChildren(
    el("span", { class: "banner-msg" }, msg),
    ...(action ? [el("button", { class: "banner-btn", onclick: action.fn }, action.label)] : []),
  );
}

async function doSignIn() { try { await signIn(); } catch (e) { SYNC_ERR = e.message; renderBanner(); } }
async function doSignOut() { try { await signOut(); } catch (e) { console.error(e); } }
function doSync() { runSync(); }

async function runSync() {
  if (!isConfigured() || !AUTH_READY || !getAccount() || !navigator.onLine || SYNCING) return;
  SYNCING = true; SYNC_ERR = ""; renderBanner();
  try {
    await flushOutbox();
    PROJECTS = await refreshProjects();
    LISTS = await refreshLists();
    updateSelects();
    await fetchUpcoming().catch(() => {});
    renderUpcoming();
  } catch (e) {
    SYNC_ERR = friendly(e);
  } finally {
    SYNCING = false;
    PENDING = await db.countOutbox();
    renderBanner();
  }
}
function friendly(e) {
  const m = e && e.message ? e.message : String(e);
  if (/401|InteractionRequired|Not signed in/i.test(m)) return "Tap Sign in to reconnect";
  if (/AADSTS(65001|65004|90094|90095)|consent|access_denied/i.test(m)) return "Chuck has to approve the app first";
  if (/Graph 403/.test(m)) return "No access to the 1_Scheduling folder";
  if (/423|locked/i.test(m)) return "File is open on the computer — will retry";
  return m;
}

async function bumpPending() { PENDING = await db.countOutbox(); renderBanner(); }

// ---- shared form bits ----
const projectOptions = () => [
  el("option", { value: "" }, PROJECTS.length ? "Select project…" : "Sign in to load projects"),
  ...PROJECTS.map((p) => el("option", { value: p.name }, p.name)),
];
const taskOptions = () => LISTS.taskTypes.map((t) => el("option", { value: t }, t));
const employeeOptions = () => [
  el("option", { value: "" }, "Select name…"),
  ...LISTS.employees.map((n) => el("option", { value: n }, n)),
];
const field = (label, control) =>
  el("label", { class: "field" }, el("span", { class: "field-label" }, label), control);

function setDefaultEmployee() {
  const sel = $("#lt-employee");
  if (sel && !sel.value) sel.value = signedInEmployee();
}

// Admin project <-> admin task go together, and neither is ever billable.
function applyAdmin(e) {
  const project = $("#lt-project"), task = $("#lt-task"), bill = $("#lt-billable");
  const wasAdmin = bill.disabled;
  if (e.target === project && project.value === CONFIG.adminProject) task.value = CONFIG.adminTask;
  if (e.target === project && project.value !== CONFIG.adminProject && task.value === CONFIG.adminTask) task.selectedIndex = 0;
  const admin = project.value === CONFIG.adminProject || task.value === CONFIG.adminTask;
  bill.disabled = admin;
  if (admin) bill.checked = false;
  else if (wasAdmin) bill.checked = true;
  showLump();
}

// Lump sum jobs: remind them to log real hours, and let Chuck enter the fee.
function showLump() {
  const p = PROJECTS.find((x) => x.name === $("#lt-project").value);
  const lump = !!(p && p.lump);
  $("#lt-lump").hidden = !lump;
  const show = CONFIG.feeEntryBy.includes(signedInEmployee()) &&
    (lump || CONFIG.feeTasks.includes($("#lt-task").value));
  $("#lt-fee-box").hidden = !show;
  if (!show) $("#lt-fee").value = "";
}

function updateSelects() {
  const options = {
    "#lt-project": projectOptions, "#sc-project": projectOptions,
    "#lt-task": taskOptions, "#sc-task": taskOptions, "#lt-employee": employeeOptions,
  };
  for (const [id, make] of Object.entries(options)) {
    const sel = $(id);
    if (!sel) continue;
    const cur = sel.value;
    sel.replaceChildren(...make());
    if ([...sel.options].some((o) => o.value === cur)) sel.value = cur;
  }
  setDefaultEmployee();
}

// ---- Log Time ----
function renderLog() {
  $("#view-log").replaceChildren(
    el("h2", {}, "Log Time"),
    field("Date", el("input", { type: "date", value: todayISO(), id: "lt-date" })),
    field("Employee", el("select", { id: "lt-employee" }, ...employeeOptions())),
    field("Project", el("select", { id: "lt-project", onchange: applyAdmin }, ...projectOptions())),
    field("Task", el("select", { id: "lt-task", onchange: applyAdmin }, ...taskOptions())),
    el("p", { class: "note", id: "lt-lump", hidden: "hidden" }, "Lump sum job. Log your actual hours."),
    field("Hours", el("input", { type: "number", inputmode: "decimal", step: "0.25", min: "0", id: "lt-hours", placeholder: "0" })),
    el("div", { id: "lt-fee-box", hidden: "hidden" },
      field("Fixed fee to bill ($)", el("input", { type: "number", inputmode: "decimal", step: "0.01", min: "0", id: "lt-fee", placeholder: "Only on one entry per billing" }))),
    field("Miles", el("input", { type: "number", inputmode: "decimal", step: "1", min: "0", id: "lt-miles", placeholder: "0" })),
    field("Per-diem nights", el("input", { type: "number", inputmode: "numeric", step: "1", min: "0", id: "lt-perdiem", placeholder: "0" })),
    el("label", { class: "field field-row" },
      el("span", { class: "field-label" }, "Billable"),
      el("input", { type: "checkbox", id: "lt-billable", checked: "checked" })),
    field("Equipment", el("input", { type: "text", id: "lt-equip", placeholder: "Optional" })),
    field("WO / PO #", el("input", { type: "text", id: "lt-wo", placeholder: "Optional" })),
    field("Notes", el("textarea", { id: "lt-notes", rows: "2", placeholder: "Optional" })),
    el("div", { class: "form-msg", id: "lt-msg" }),
    el("button", { class: "save", onclick: saveTime }, "Save entry"),
  );
  setDefaultEmployee();
}

async function saveTime() {
  const project = $("#lt-project").value;
  const hours = $("#lt-hours").value;
  const employee = $("#lt-employee").value;
  if (!employee) return flash($("#lt-msg"), "Pick your name.", false);
  if (!project) return flash($("#lt-msg"), "Pick a project.", false);
  if (!hours || Number(hours) <= 0) return flash($("#lt-msg"), "Enter hours.", false);
  const p = PROJECTS.find((x) => x.name === project);
  await db.addOutbox({ kind: "timelog", payload: {
    employee, date: $("#lt-date").value, project, client: p ? p.client : "",
    taskType: $("#lt-task").value, hours, mileage: $("#lt-miles").value,
    perDiemNights: $("#lt-perdiem").value, billable: $("#lt-billable").checked,
    equipment: $("#lt-equip").value, wo: $("#lt-wo").value, notes: $("#lt-notes").value,
    fee: $("#lt-fee").value, reportSubmitted: false,
  } });
  await bumpPending();
  renderLog();
  flash($("#lt-msg"), "Saved.", true);
  runSync();
}

// ---- Schedule ----
function renderSchedule() {
  $("#view-schedule").replaceChildren(
    el("h2", {}, "Schedule"),
    el("div", { class: "section-label" }, "Next 30 days"),
    el("div", { id: "sc-list", class: "cards" }, el("p", { class: "hint" }, "Loading…")),
    el("div", { class: "section-label" }, "Add to schedule"),
    field("Date", el("input", { type: "date", value: todayISO(), id: "sc-date" })),
    field("Project", el("select", { id: "sc-project" }, ...projectOptions())),
    field("Task", el("select", { id: "sc-task" }, ...taskOptions())),
    field("Notes", el("textarea", { id: "sc-notes", rows: "2", placeholder: "Optional" })),
    el("div", { class: "form-msg", id: "sc-msg" }),
    el("button", { class: "save", onclick: saveSchedule }, "Add to schedule"),
  );
  renderUpcoming();
}

async function saveSchedule() {
  const project = $("#sc-project").value;
  if (!project) return flash($("#sc-msg"), "Pick a project.", false);
  await db.addOutbox({ kind: "calendar", payload: {
    date: $("#sc-date").value, project, task: $("#sc-task").value, notes: $("#sc-notes").value,
  } });
  await bumpPending();
  renderSchedule();
  flash($("#sc-msg"), "Added.", true);
  await runSync();
  renderUpcoming();
}

// Upcoming-schedule list (next 30 days) — merges the synced Calendar with not-yet-synced adds.
async function loadSchedule() {
  await renderUpcoming();
  if (!isConfigured() || !AUTH_READY || !getAccount() || !navigator.onLine) return;
  try { await fetchUpcoming(); await renderUpcoming(); } catch (e) { /* keep cached view */ }
}

async function renderUpcoming() {
  const list = $("#sc-list");
  if (!list) return;
  const cached = (await db.getCache("calendar")) || [];
  const pending = (await db.allOutbox())
    .filter((o) => o.kind === "calendar")
    .map((o) => ({ project: o.payload.project, task: o.payload.task, notes: o.payload.notes, date: dateToSerial(o.payload.date), pending: true }));
  const today = dateToSerial(todayISO());
  const items = [...cached, ...pending]
    .filter((x) => typeof x.date === "number" && x.date >= today && x.date <= today + 30 && (x.project || x.task || x.notes))
    .sort((a, b) => a.date - b.date);
  if (!items.length) {
    list.replaceChildren(el("p", { class: "hint" },
      getAccount() ? "Nothing scheduled in the next 30 days." : "Sign in to load your schedule."));
    return;
  }
  list.replaceChildren(...items.map(calCard));
}

function calCard(x) {
  const sub = [x.project && x.task ? x.task : null, x.notes].filter(Boolean).join(" · ");
  return el("div", { class: "card" },
    el("div", { class: "card-top" },
      el("span", { class: "card-proj" }, x.project || x.task || "(scheduled)"),
      el("span", { class: "card-date" }, fmtDateDay(x.date))),
    sub ? el("div", { class: "card-sub" }, sub) : null,
    x.pending ? el("div", { class: "chips" }, el("span", { class: "chip pending" }, "pending sync")) : null,
  );
}

function fmtDateDay(serial) {
  try {
    const [y, m, d] = serialToISO(serial).split("-").map(Number);
    return new Date(y, m - 1, d).toLocaleDateString(undefined, { weekday: "short", month: "short", day: "numeric" });
  } catch { return String(serial); }
}

// ---- Status (recent entries + quick toggles) ----
function renderStatus() {
  $("#view-status").replaceChildren(
    el("h2", {}, "Status"),
    el("p", { class: "hint" }, getAccount()
      ? "Open this tab to load recent entries."
      : "Recent entries and quick toggles appear here once you sign in."),
  );
}

async function loadStatus() {
  const v = $("#view-status");
  if (!isConfigured() || !AUTH_READY || !getAccount()) return renderStatus();
  if (!navigator.onLine) {
    return v.replaceChildren(el("h2", {}, "Status"), el("p", { class: "hint" }, "Offline — connect to see recent entries."));
  }
  v.replaceChildren(el("h2", {}, "Status"), el("p", { class: "hint" }, "Loading recent entries…"));
  try {
    renderStatusList(await recentTimeLog(20));
  } catch (e) {
    v.replaceChildren(el("h2", {}, "Status"), el("p", { class: "hint err" }, friendly(e)));
  }
}

function renderStatusList(rows) {
  const body = rows.length ? rows.map(rowCard) : [el("p", { class: "hint" }, "No entries yet.")];
  $("#view-status").replaceChildren(
    el("h2", {}, "Status"),
    el("p", { class: "hint" }, "Tap a chip to flip it — saves to the workbook."),
    el("div", { class: "cards" }, ...body),
    el("button", { class: "linkbtn", onclick: doSignOut }, "Sign out"),
  );
}

function rowCard(r) {
  const billOn = r.billable === "Y";
  const repOn = r.reportSubmitted === "Yes";
  const bill = el("button", { class: `chip ${billOn ? "on" : ""}` }, "Billable");
  bill.addEventListener("click", () => toggleChip(bill, r, "billable"));
  const rep = el("button", { class: `chip ${repOn ? "on" : ""}` }, "Report");
  rep.addEventListener("click", () => toggleChip(rep, r, "report"));
  return el("div", { class: "card" },
    el("div", { class: "card-top" },
      el("span", { class: "card-proj" }, r.project || "(no project)"),
      el("span", { class: "card-date" }, fmtDate(r.date))),
    el("div", { class: "card-sub" }, [r.employee, r.task, `${r.hours || 0} hr`].filter(Boolean).join(" · ")),
    el("div", { class: "chips" }, bill, rep,
      r.invoice ? el("span", { class: "chip invoiced" }, `Invoiced ${r.invoice}`) : null),
  );
}

async function toggleChip(node, r, which) {
  const wasOn = node.classList.contains("on");
  const yes = !wasOn;
  node.classList.toggle("on", yes); // optimistic
  try {
    if (which === "billable") { await setBillable(r.row, yes); r.billable = yes ? "Y" : "N"; }
    else { await setReportSubmitted(r.row, yes); r.reportSubmitted = yes ? "Yes" : "No"; }
  } catch (e) {
    node.classList.toggle("on", wasOn); // revert
    alert(friendly(e));
  }
}

function fmtDate(serial) {
  if (serial == null || serial === "") return "";
  try { return serialToISO(serial); } catch { return String(serial); }
}

function flash(node, text, ok) {
  if (!node) return;
  node.textContent = text;
  node.className = "form-msg " + (ok ? "ok" : "err");
}

boot();
