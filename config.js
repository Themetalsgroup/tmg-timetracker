// config.js — central settings for the TMG Time Tracker PWA.
// Fill clientId/tenantId after the one-time Microsoft (Entra) app registration.

export const CONFIG = {
  // --- Microsoft 365 sign-in (from Entra "App registrations") ---
  clientId: "24df039c-58b0-40c3-98b0-568c3ca30acb",
  tenantId: "5f2ce972-43b9-44ba-8097-6cbcdd4de03e",
  // Files.ReadWrite only reaches the signed-in user's own OneDrive. The workbook lives on
  // the TMG SharePoint site, so the .All (delegated) scope is needed. It still only opens
  // files the signed-in person already has access to.
  scopes: ["User.Read", "Files.ReadWrite.All"],

  // --- Master workbook on the TMG SharePoint site (moved from OneDrive Dec 2026) ---
  // driveId = the site's Documents library; the path is relative to that library's root.
  driveId: "b!-s2q6MRRO0qMGwlWQkx0vGSdh8sEgZxGsXwzUSLPobY92n1K0d51RaXMsIhPoa9t",
  workbookPath: "/1_Scheduling/TMG_Time_Tracker_v2 1.xlsx",

  // --- Sheet names + the row ceilings baked into the workbook's formulas ---
  sheets: { timeLog: "Time Log", calendar: "Calendar", projects: "Projects", lists: "Lists" },
  timeLogMaxRow: 1000, // the TimeLog table and its formulas stop here — never write past it
  calendarMaxRow: 203,

  // Who is logging. Keyed by the part of the sign-in address before the @. The values must
  // match the Employees list on the workbook's Lists sheet. Someone not listed here can
  // still use the app: they pick their name from the dropdown.
  employeeByLogin: { cpennington: "Chuck", afletcher: "Ashley" },

  // Office time. Picking this project or task turns Billable off.
  adminProject: "Admin",
  adminTask: "Admin (Nonbillable)",

  // Lump sum jobs (Projects "Billing Type") log actual hours; the fee goes in its own column,
  // once per billing. Only these people see the fee box, for lump sum jobs and these tasks.
  feeEntryBy: ["Chuck"],
  feeTasks: ["WQT", "WPS/PQR"],

  // FALLBACKS ONLY, used until the first sync. The live lists come from the workbook's
  // Lists sheet (A = task types, C = employees), so add new ones there, not here.
  // Graph PATCH bypasses Excel's data validation, so these must match it exactly.
  employees: ["Chuck", "Ashley"],
  taskTypes: [
    "UT", "VT", "MT", "Shop Inspection", "Field Inspection", "WQT", "WPS/PQR", "Consulting",
    "Structural Framing", "Bolting", "Bolt Testing - Skidmore", "Reinspection",
    "Anchor Bolts", "Shear Studs", "Decking", "Drone/UAV", "Anchor Proof-Load", "PT",
    "Coatings", "GPR", "Travel", "Office", "Training", "Other",
    "NDT Level II", "NDT Level III", "Project Management", "Admin (Nonbillable)",
  ],
};

// True once the Microsoft IDs above have been filled in.
export const isConfigured = () =>
  !!CONFIG.clientId && !CONFIG.clientId.startsWith("PASTE_") &&
  !!CONFIG.tenantId && !CONFIG.tenantId.startsWith("PASTE_");

// Sample projects so the app is usable/demoable before Microsoft is wired up.
// Once signed in, the real (Active-only) Projects list replaces these.
export const SAMPLE_PROJECTS = [
  { name: "Tift County 7th & 8th", number: "TMG-26-014", client: "Cornerstone Engineering Consultants, Inc." },
  { name: "Archbold Ortho - Thomasville", number: "TMG-2026-006", client: "UES" },
  { name: "Jackson-Cook On-Call CSA", number: "TMG-2026-003", client: "Jackson-Cook, LC" },
  { name: "Crisp Regional - OR Suite", number: "TMG-2026-011", client: "UES" },
];
