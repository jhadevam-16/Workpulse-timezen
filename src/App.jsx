import { useState, useEffect, useRef, useMemo, useCallback } from "react";
import { LineChart, Line, BarChart, Bar, PieChart, Pie, Cell, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer } from "recharts";
import * as XLSX from "xlsx";

/*  TOKENS  */
const C = {
  bg: "#F5F1EC", sidebar: "#F5F1EC", card: "#FFFFFF", cardHov: "#FDF9F5",
  border: "#E5DDD5", border2: "#D6CCC2", text: "#0A0A0A", muted: "#3D3D3D",
  dim: "#1A1A1A", accent: "#3B82F6", accent2: "#6366F1", green: "#10B981",
  amber: "#F59E0B", red: "#EF4444", pink: "#EC4899", cyan: "#06B6D4", purple: "#8B5CF6"
};
const MONO = "'JetBrains Mono', 'Courier New', monospace";
const SYNE = "system-ui, sans-serif";
const GRAD_ADMIN = "linear-gradient(135deg,#F59E0B,#EF4444)";
const GRAD_LEAD = "linear-gradient(135deg,#3B82F6,#6366F1)";
const GRAD_EMP = "linear-gradient(135deg,#10B981,#06B6D4)";
const GRAD_ACC = "linear-gradient(135deg,#3B82F6,#6366F1)";
const AVC = [["#3B82F6","#6366F1"],["#10B981","#06B6D4"],["#EC4899","#8B5CF6"],["#F59E0B","#EF4444"],["#06B6D4","#3B82F6"],["#8B5CF6","#EC4899"]];

/*  LIVE DATES (always uses the real current date)  */
const _today       = new Date();
const _pad         = n => String(n).padStart(2, "0");
const _fmt         = d => `${d.getFullYear()}-${_pad(d.getMonth()+1)}-${_pad(d.getDate())}`;
const _yesterday   = new Date(_today); _yesterday.setDate(_today.getDate() - 1);
const _twodago     = new Date(_today); _twodago.setDate(_today.getDate() - 2);
const DEMO_TODAY     = _fmt(_today);
const DEMO_YESTERDAY = _fmt(_yesterday);
const DEMO_2DAGO     = _fmt(_twodago);

/*  Report edit cutoff 
   Reports older than 30 days are read-only  edit buttons are
   hidden and startEdit calls are blocked.                       */
const EDIT_CUTOFF_DAYS = 30;
/* A user must log this many minutes per WEEKDAY (8 hours) to be considered
   "done" for that day. Below this on any weekday => counts as a Missing report. */
const REQUIRED_DAILY_MINS = 480;
function isReportEditable(dateStr) {
  if (!dateStr) return false;
  const cutoff = new Date(_today);
  cutoff.setDate(cutoff.getDate() - EDIT_CUTOFF_DAYS);
  /* Parse as local midnight so the comparison matches DEMO_TODAY logic */
  const reportDate = new Date(dateStr + "T00:00:00");
  return reportDate >= cutoff;
}
/* LEADS and EMPLOYEES dummy arrays removed  all data now comes from the DB via the users state */
const LEADS     = [];  // kept so any stray reference doesn't throw; not used for display
const EMPLOYEES = [];  // kept so any stray reference doesn't throw; not used for display

/* Colour palette assigned to leads by position (cycles if > palette length) */
const TEAM_COLORS = ["#3B82F6","#EC4899","#10B981","#F59E0B","#8B5CF6","#EF4444","#06B6D4","#D946EF"];
const TASK_OPTS = ["New Development", "Support", "Maintenance", "Research", "Meeting", "Time Off"];
const LOC_OPTS  = ["Asia", "US", "UK-IW", "UK-TJC", "Germany", "Global"];
/*  Extended location options for Log Time form  */
const LOG_LOC_OPTS = ["Asia", "US", "UK-IW", "UK-TJC", "Germany", "MFS", "Global", "Leave"];
const TEAM_OPTS = ["Engineering", "Design", "QA", "Product"];
const FL = { Asia: "🌏", US: "🇺🇸", "UK-IW": "🇬🇧", "UK-TJC": "🇬🇧", Germany: "🇩🇪", IW: "🇬🇧", MFS: "🏢", Global: "🌐" };
const TICO = { "New Development": "🛠️", Support: "🎧", Maintenance: "🔧", Research: "🔎", Meeting: "👥", "Time Off": "🏖️" };

const INITIAL_REPORTS = []; // No pre-seeded demo data  all reports come from real submissions

/*
 * INITIAL_USERS has been intentionally removed.
 * Users are created ONLY by Admins or Leads via the portal UI.
 * On a brand-new database, insert the first admin manually:
 *
 *   POST /api/users/add
 *   { id:"admin1", name:"Super Admin", email:"admin@workpulse.io",
 *     password:"<your-password>", role:"admin", team:"All Teams",
 *     pos:"Super Admin", avatar:"SA", status:"active", createdBy:"system" }
 *
 * The server will bcrypt-hash the password before storing it.
 */
const INITIAL_USERS = [];  // kept so useState(INITIAL_USERS) compiles without change

/*  SQL DATABASE STORAGE (via Express + MSSQL server)  */
/*
  All data is persisted to Microsoft SQL Server through a lightweight
  Express server (server.cjs) running on port 6011.

  Run the server first:  node server.cjs
  Then start React:      npm start

  Tables created automatically on first run:
     WorkPulse_TimeLog   every Log Time submission
     WorkPulse_Users     all user accounts (auto-synced)
*/
const API_BASE = import.meta.env.VITE_API_URL ?? "http://localhost:0000/api";

/*  ─── AUTH TOKEN ───────────────────────────────────────────────
    The server issues a signed token at login; we send it as a
    Bearer header on every API call so the backend can verify
    identity + role. Persisted in localStorage so it survives a
    page reload.                                                    */
let _authToken = null;
try { _authToken = localStorage.getItem("wp_token") || null; } catch (_) { /* ignore */ }

function setAuthToken(t) {
  _authToken = t || null;
  try {
    if (t) localStorage.setItem("wp_token", t);
    else   localStorage.removeItem("wp_token");
  } catch (_) { /* ignore */ }
}

/* fetch wrapper that attaches the Bearer token and, on a 401, clears
   the session and signals the app to log out. */
async function apiFetch(url, opts = {}) {
  const headers = { ...(opts.headers || {}) };
  if (_authToken) headers["Authorization"] = `Bearer ${_authToken}`;
  const res = await fetch(url, { ...opts, headers });
  if (res.status === 401) {
    setAuthToken(null);
    try { window.dispatchEvent(new Event("wp-auth-expired")); } catch (_) { /* ignore */ }
  }
  return res;
}

/*  TIMELOG API  */

/* Load all timelog rows from SQL and reconstruct report objects */
async function dbLoadReports(allUsers) {
  try {
    const res = await apiFetch(`${API_BASE}/timelog`);
    if (!res.ok) return [];
    const { rows } = await res.json();
    if (!rows || rows.length === 0) return [];

    return rows.map((row, idx) => {
      const cleanEmail = (row.Email_ID || "").toLowerCase().trim();
      const userRec    = allUsers.find(u => (u.email || "").toLowerCase() === cleanEmail);

      /* Format a DATE value to YYYY-MM-DD.
         After the server fix the value arrives as a plain "YYYY-MM-DD" string 
         handle that first.  The Date-object fallback uses LOCAL date parts
         (getFullYear/Month/Date) instead of toISOString() so that UTC+ timezones
         (e.g. IST UTC+5:30) don't silently shift the date back by one day.     */
      const dateStr = (() => {
        if (!row.Date) return "";
        if (typeof row.Date === "string" && /^\d{4}-\d{2}-\d{2}$/.test(row.Date))
          return row.Date;                               // already a clean string
        const dt = row.Date instanceof Date ? row.Date : new Date(row.Date);
        const y  = dt.getFullYear();
        const m  = String(dt.getMonth() + 1).padStart(2, "0");
        const d  = String(dt.getDate()).padStart(2, "0");
        return `${y}-${m}-${d}`;                        // local date  matches DEMO_TODAY
      })();

      /* Submitted_At is DATETIME2  ISO string is fine here (used for display/sort only) */
      const submittedStr = row.Submitted_At
        ? (row.Submitted_At instanceof Date ? row.Submitted_At : new Date(row.Submitted_At)).toISOString()
        : "";

      return {
        id:          `db_${row.ID}_${idx}`,
        dbId:        row.ID,               // integer PK  used for UPDATE / DELETE
        userId:      userRec?.id      || cleanEmail || `unknown_${idx}`,
        userRole:    userRec?.role    || "employee",
        /* For a lead's own report, leadId must be the lead's own ID (matching
           how LogTimeForm submits: user.leadId || user.id).  In WorkPulse_Users,
           leads have leadId = "" so userRec.leadId would be empty  we fall back
           to userRec.id so the report is correctly grouped under that lead's team. */
        leadId:      (userRec?.role === "lead" ? userRec?.id : userRec?.leadId) || "",
        name:        row.Name         || "",
        email:       cleanEmail,
        date:        dateStr,
        location:    row.Location     || "",
        minutes:     parseInt(row.Minutes_Worked) || 0,
        project:     row.Project_Name || "",
        task:        row.Task_Type    || "",
        jiraNo:      row.JIRA_No      || "",
        destination: row.Destination  || "",
        description: row.Description  || "",
        submittedAt: submittedStr,
      };
    }).filter(r => r.date && /^\d{4}-\d{2}-\d{2}$/.test(r.date));
  } catch (err) {
    console.warn("[WorkPulse] DB load reports failed:", err);
    return [];
  }
}

/* Insert one report row  Submitted_At is auto-stamped by the DB.
   Returns { ok, dbId, count } so the caller can store the integer PK. */
async function dbAddReport(entry) {
  const res = await apiFetch(`${API_BASE}/timelog/add`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      name:        entry.name        || "",
      email:       entry.email       || "",
      date:        entry.date        || "",
      location:    entry.location    || "",
      minutes:     parseInt(entry.minutes) || 0,
      project:     entry.project     || "",
      task:        entry.task        || "",
      jiraNo:      entry.jiraNo      || "",
      destination: entry.destination || entry.location || "",
      description: entry.description || "",
    }),
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error(`DB insert failed (${res.status}): ${body.error || "unknown error"}`);
  }
  return res.json(); // { ok, dbId, count }
}

/* Update editable fields  matched by the integer PK (report.dbId) */
async function dbUpdateReport(report, updatedData) {
  if (!report.dbId) { console.warn("[WorkPulse] dbUpdateReport: no dbId on report"); return; }
  try {
    const merged = { ...report, ...updatedData };
    await apiFetch(`${API_BASE}/timelog/update`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        id:          report.dbId,
        location:    merged.location    || "",
        minutes:     parseInt(merged.minutes) || 0,
        project:     merged.project     || "",
        task:        merged.task        || "",
        jiraNo:      merged.jiraNo      || "",
        destination: merged.destination || merged.location || "",
        description: merged.description || "",
        date:        merged.date        || "",
      }),
    });
  } catch (err) { console.warn("[WorkPulse] DB update report failed:", err); }
}

/* Delete one row  matched by the integer PK (report.dbId) */
async function dbDeleteReport(report) {
  if (!report.dbId) { console.warn("[WorkPulse] dbDeleteReport: no dbId on report"); return; }
  try {
    await apiFetch(`${API_BASE}/timelog/delete`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ id: report.dbId }),
    });
  } catch (err) { console.warn("[WorkPulse] DB delete report failed:", err); }
}

/* Get total row count */
async function dbGetRowCount() {
  try {
    const res = await apiFetch(`${API_BASE}/timelog/count`);
    const { count } = await res.json();
    return count || 0;
  } catch (_) { return 0; }
}

/* Trigger CSV download from SQL export endpoint */
async function dbDownloadCSV() {
  try {
    const res  = await apiFetch(`${API_BASE}/timelog/export-csv`);
    const blob = await res.blob();
    const url  = URL.createObjectURL(blob);
    const a    = Object.assign(document.createElement("a"), {
      href: url, download: `WorkPulse_TimeLog_${new Date().toISOString().slice(0, 10)}.csv`,
    });
    document.body.appendChild(a); a.click(); document.body.removeChild(a); URL.revokeObjectURL(url);
  } catch (err) { console.warn("[WorkPulse] DB export CSV failed:", err); }
}

/* Delete all timelog rows  server verifies the requester is an admin */
async function dbClearTimelog(userId) {
  try {
    await apiFetch(`${API_BASE}/timelog/clear`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ requesterId: userId || "" }),
    });
  } catch (_) {}
}

/*  USERS API  */

/* Load all users from SQL and map DB columns  app object shape */
async function dbLoadUsers() {
  try {
    const res = await apiFetch(`${API_BASE}/users`);
    if (!res.ok) return [];
    const { users } = await res.json();
    if (!users || users.length === 0) return [];
    return users.map(u => ({
      id:        u.ID,
      name:      u.Full_Name,
      email:     u.Email,
      password:  "",        // hash is never loaded into frontend state
      role:      u.Role,
      team:      u.Team,
      pos:       u.Position,
      status:    u.Status,
      leadId:    u.Lead_ID    || "",
      empId:     u.Emp_ID     || undefined,
      avatar:    u.Avatar     || "",
      createdBy: u.Created_By || "system",
      /* Created_At is DATETIME2  mssql returns a Date object */
      createdAt: u.Created_At
        ? (u.Created_At instanceof Date ? u.Created_At : new Date(u.Created_At)).toISOString()
        : "",
    }));
  } catch (err) {
    console.warn("[WorkPulse] DB load users failed:", err);
    return [];
  }
}

/* Full sync: upsert all users, delete removed ones.
   Password is NEVER sent  the server ignores it on UPDATE anyway,
   but we strip it here as an explicit safety measure.             */
async function dbSyncUsers(users) {
  try {
    const safeUsers = users.map(({ password: _pw, ...rest }) => rest);
    await apiFetch(`${API_BASE}/users/sync`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ users: safeUsers }),
    });
  } catch (err) { console.warn("[WorkPulse] DB sync users failed:", err); }
}

/* Fetch team names from WorkPulse_Teams table (dedicated table, always accurate).
   Returns { leadId -> teamName } map, e.g. { l1: "AI/ML", l2: "ERP", l3: "QA" }  */
async function dbFetchTeamNames() {
  try {
    const res = await apiFetch(`${API_BASE}/teams/names`);
    if (!res.ok) return null;
    const { teams } = await res.json();
    // teams = [{ leadId: "l1", teamName: "AI/ML" }, ...]
    return Object.fromEntries(teams.map(t => [t.leadId, t.teamName]));
  } catch (err) {
    console.warn("[WorkPulse] dbFetchTeamNames failed:", err);
    return null;
  }
}

/* Seed WorkPulse_Teams with initial names if the table is empty.
   Uses IF NOT EXISTS so it never overwrites a renamed team.      */
async function dbSeedTeamNames(leads) {
  try {
    await apiFetch(`${API_BASE}/teams/seed`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        teams: leads.map(l => ({ leadId: l.id, teamName: l.team })),
      }),
    });
  } catch (err) {
    console.warn("[WorkPulse] dbSeedTeamNames failed:", err);
  }
}

/* Rename a team  updates WorkPulse_Users AND WorkPulse_Teams */
async function dbRenameTeam(oldName, newName, leadId) {
  const res = await apiFetch(`${API_BASE}/teams/rename`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ oldName, newName, leadId }),
  });
  if (!res.ok) {
    if (res.status === 404) throw new Error("Server not updated  please restart server.cjs.");
    const body = await res.json().catch(() => ({}));
    throw new Error(body.error || `Server error (${res.status})`);
  }
  return res.json();
}

/* Hard-delete a user account  also removes their timelog rows server-side */
async function dbDeleteUser(id) {
  const res = await apiFetch(`${API_BASE}/users/delete`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ id }),
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error(body.error || `HTTP ${res.status}`);
  }
  return res.json(); // { ok, timelogDeleted }
}
/* Update a user's name, email, position and avatar server-side.
   Uses the dedicated /update-profile endpoint (plain SQL UPDATE)
   instead of the sync MERGE so FK CASCADE on Email works reliably. */
async function dbUpdateProfile(id, { name, email, pos, avatar }) {
  const res = await apiFetch(`${API_BASE}/users/update-profile`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ id, name, email, pos, avatar }),
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error(body.error || `HTTP ${res.status}`);
  }
  return res.json(); // { ok: true }
}
async function dbAddUser(userData) {
  const res = await apiFetch(`${API_BASE}/users/add`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(userData),
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error(body.error || `HTTP ${res.status}`);
  }
  return res.json();
}

/* Update a user's password server-side (bcrypt hashed).
   Used by the forgot-password flow  errors are thrown so the
   caller's catch block can show the failure to the user.        */
async function dbUpdatePassword(id, newPassword) {
  const res = await apiFetch(`${API_BASE}/users/update-password`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ id, newPassword }),
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error(body.error || `HTTP ${res.status}`);
  }
  return res.json();
}

/* Verify current password and change to new  returns { ok } or throws with server error message */
async function dbChangePassword(id, currentPassword, newPassword) {
  const res = await apiFetch(`${API_BASE}/users/change-password`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ id, currentPassword, newPassword }),
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error(body.error || `HTTP ${res.status}`);
  }
  return res.json(); // { ok: true }
}

/* Server-side login  validates against bcrypt hash in DB */
async function dbServerLogin(email, password, turnstileToken) {
  /* Plain fetch (not apiFetch): a 401 here means "wrong credentials",
     which must surface as an error — not trigger the session-expired flow. */
  const res = await fetch(`${API_BASE}/auth/login`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ email, password, turnstileToken }),
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    const raw  = body.error || "";
    /* Strip any message that leaks internals: IP addresses, ports, SQL details, stack traces */
    const looksPrivate = /\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}|:\d{4,5}|mssql|sql server|database|db_|stack|at Object\.|at async/i.test(raw);
    const safeMsg = looksPrivate
      ? "Login failed due to a server error. Please try again."
      : (raw || "Invalid email or password");
    throw new Error(safeMsg);
  }
  return res.json(); // { ok, user, token }
}


const PAGE_META = {
  dashboard:   { title: "Dashboard",             subtitle: "Overview of your monitoring data" },
  employees:   { title: "Employees",             subtitle: "All team members across the organisation" },
  myteam:      { title: "My Team",               subtitle: "Your direct reports and their activity" },
  teams:       { title: "Teams",                 subtitle: "All teams and performance overview" },
  reports:     { title: "Organization Reports",  subtitle: "Company-wide work report tracking & analytics" },
  teamreports: { title: "Team Reports",          subtitle: "Your team's daily report activity and missing tracker" },
  myreports:   { title: "My Reports",            subtitle: "Your personal work history and submissions" },
  logtime:     { title: "Log Time",              subtitle: "Record your daily work session" },
  analytics:   { title: "Analytics",             subtitle: "Performance insights and trends" },
  profile:     { title: "Profile",               subtitle: "Your account details" },
  settings:    { title: "Settings",              subtitle: "Preferences and portal configurations" },
  createuser:  { title: "Create User/Team",      subtitle: "Add new accounts or create a new team" },
  manageusers: { title: "Manage Users",          subtitle: "View, edit and manage all portal accounts" },
};

/*  HELPERS  */
const getGreeting = () => { const h = new Date().getHours(); if (h < 12) return "Good morning"; if (h < 17) return "Good afternoon"; return "Good evening"; };

/* Eye / crossed-eye SVG icons for password toggle */
const EyeIcon = () => (
  <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
    <path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/>
    <circle cx="12" cy="12" r="3"/>
  </svg>
);
const EyeOffIcon = () => (
  <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
    <path d="M17.94 17.94A10.07 10.07 0 0 1 12 20c-7 0-11-8-11-8a18.45 18.45 0 0 1 5.06-5.94"/>
    <path d="M9.9 4.24A9.12 9.12 0 0 1 12 4c7 0 11 8 11 8a18.5 18.5 0 0 1-2.16 3.19"/>
    <path d="M14.12 14.12a3 3 0 1 1-4.24-4.24"/>
    <line x1="1" y1="1" x2="23" y2="23"/>
  </svg>
);
const fmtDate = d => { if (!d) return ""; try { const s = (typeof d === "string" && /^\d{4}-\d{2}-\d{2}$/.test(d)) ? d : (() => { const dt = new Date(d); if (isNaN(dt)) return null; return dt.toISOString().slice(0,10); })(); if (!s) return ""; const [y,m,dd] = s.split("-"); return `${dd}/${m}/${y}`; } catch(_) { return ""; } };
const fmtDay  = d => { const wd = new Date(d + "T00:00:00").toLocaleDateString("en-US", { weekday: "long" }); const [y,m,dd] = d.split("-"); return `${wd}, ${dd}/${m}/${y}`; };

/* Format minutes into a human-readable duration.
   30  "30m"  |  60  "1h"  |  90  "1h 30m"  |  120  "2h"  */
const fmtMins = (mins) => {
  const m = Math.floor(mins || 0);
  if (m <= 0)  return "0m";
  const h = Math.floor(m / 60);
  const r = m % 60;
  if (h === 0) return `${r}m`;
  if (r === 0) return `${h}h`;
  return `${h}h ${r}m`;
};

/* Allowed corporate email domains */
const ALLOWED_DOMAINS = ["@vaibhavglobal.com", "@vglgroup.com"];
const isValidCorpEmail = (email) => {
  const e = (email || "").trim().toLowerCase();
  return ALLOWED_DOMAINS.some(d => e.endsWith(d));
};
const DOMAIN_ERR = `Email must end with ${ALLOWED_DOMAINS.join(" or ")}`;

/* Password must be alphanumeric only (letters + digits, no special characters) */
const PW_REGEX   = /^[a-zA-Z0-9]+$/;
const PW_MIN     = 6;
const PW_ERR_LEN = `Password must be at least ${PW_MIN} characters`;
const PW_ERR_CHR = "Password must contain only letters and numbers (no special characters)";
const getInitials = n => n.trim().split(/\s+/).map(w => w[0]).join("").toUpperCase().slice(0, 2);

function filterByDate(reports, filter, customFrom, customTo) {
  // Helper: safely get a trimmed date string (returns "" for null/undefined)
  const safeDate = d => (d ? String(d).trim() : "");
  if (filter === "today")
    return reports.filter(r => safeDate(r.date) === DEMO_TODAY);
  if (filter === "yesterday") {
    const d = new Date(_today); d.setDate(d.getDate() - 1);
    const yest = _fmt(d);
    return reports.filter(r => safeDate(r.date) === yest);
  }
  if (filter === "current_week") {
    const d = new Date(_today);
    const dow = d.getDay();
    d.setDate(d.getDate() - (dow === 0 ? 6 : dow - 1));
    const from = _fmt(d);
    return reports.filter(r => { const rd = safeDate(r.date); return rd >= from && rd <= DEMO_TODAY; });
  }
  if (filter === "past_week") {
    const d = new Date(_today);
    const dow = d.getDay();
    const daysToMon = dow === 0 ? 6 : dow - 1;
    const pastSun = new Date(d); pastSun.setDate(d.getDate() - daysToMon - 1);
    const pastMon = new Date(pastSun); pastMon.setDate(pastSun.getDate() - 6);
    const from = _fmt(pastMon); const to = _fmt(pastSun);
    return reports.filter(r => { const rd = safeDate(r.date); return rd >= from && rd <= to; });
  }
  if (filter === "month") {
    const d = new Date(_today); d.setDate(1);
    const from = _fmt(d);
    return reports.filter(r => { const rd = safeDate(r.date); return rd >= from && rd <= DEMO_TODAY; });
  }
  if (filter === "custom") {
    const f = customFrom ? customFrom.trim() : "";
    const t = customTo   ? customTo.trim()   : "";
    if (f && t) return reports.filter(r => { const rd = safeDate(r.date); return rd >= f && rd <= t; });
    if (f)      return reports.filter(r => safeDate(r.date) >= f);
  }
  return reports;
}

/* Inclusive { from, to } YYYY-MM-DD range for a filter (mirrors filterByDate).
   Returns null for "all"/unbounded ranges so the caller can pick a fallback. */
function getPeriodRange(filter, customFrom, customTo) {
  if (filter === "today") return { from: DEMO_TODAY, to: DEMO_TODAY };
  if (filter === "yesterday") {
    const d = new Date(_today); d.setDate(d.getDate() - 1);
    const yest = _fmt(d);
    return { from: yest, to: yest };
  }
  if (filter === "current_week") {
    const d = new Date(_today); const dow = d.getDay();
    d.setDate(d.getDate() - (dow === 0 ? 6 : dow - 1));
    return { from: _fmt(d), to: DEMO_TODAY };
  }
  if (filter === "past_week") {
    const d = new Date(_today); const dow = d.getDay();
    const daysToMon = dow === 0 ? 6 : dow - 1;
    const pastSun = new Date(d); pastSun.setDate(d.getDate() - daysToMon - 1);
    const pastMon = new Date(pastSun); pastMon.setDate(pastSun.getDate() - 6);
    return { from: _fmt(pastMon), to: _fmt(pastSun) };
  }
  if (filter === "month") {
    const d = new Date(_today); d.setDate(1);
    return { from: _fmt(d), to: DEMO_TODAY };
  }
  if (filter === "custom") {
    const f = customFrom ? customFrom.trim() : "";
    const t = customTo   ? customTo.trim()   : "";
    if (f) return { from: f, to: (t && t < DEMO_TODAY) ? t : DEMO_TODAY };
  }
  return null;
}

/* Every weekday (Mon–Fri) YYYY-MM-DD in an inclusive range, capped at today.
   Weekends are excluded — they never require the 8-hour log. */
function weekdaysInRange(range) {
  if (!range) return [];
  const out = [];
  const end = new Date(((range.to < DEMO_TODAY ? range.to : DEMO_TODAY)) + "T00:00:00");
  for (let d = new Date(range.from + "T00:00:00"); d <= end; d.setDate(d.getDate() + 1)) {
    const dow = d.getDay();
    if (dow !== 0 && dow !== 6) out.push(_fmt(d));
  }
  return out;
}

/* Set of userIds who logged at least REQUIRED_DAILY_MINS (8h) across the given
   single-day reports. Used by the Report Status trackers so "done" matches the
   8-hour rule used by the Missing Reports cards, not just "submitted anything". */
function fullDayUserIds(dayReports) {
  const mins = {};
  (dayReports || []).forEach(r => { mins[r.userId] = (mins[r.userId] || 0) + (parseInt(r.minutes) || 0); });
  return new Set(Object.keys(mins).filter(uid => mins[uid] >= REQUIRED_DAILY_MINS));
}

/* Returns a compact "DD Mon – DD Mon" range string for week/month filters, null otherwise */
function getFilterDateStr(filter) {
  const fmt = dt => dt.toLocaleDateString("en-GB", { day: "2-digit", month: "short" });
  if (filter === "yesterday") {
    const d = new Date(_today); d.setDate(d.getDate() - 1);
    return fmt(d);
  }
  if (filter === "current_week") {
    const d = new Date(_today); const dow = d.getDay();
    d.setDate(d.getDate() - (dow === 0 ? 6 : dow - 1));
    return `${fmt(d)} – ${fmt(_today)}`;
  }
  if (filter === "past_week") {
    const d = new Date(_today); const dow = d.getDay();
    const daysToMon = dow === 0 ? 6 : dow - 1;
    const pastSun = new Date(d); pastSun.setDate(d.getDate() - daysToMon - 1);
    const pastMon = new Date(pastSun); pastMon.setDate(pastSun.getDate() - 6);
    return `${fmt(pastMon)} – ${fmt(pastSun)}`;
  }
  if (filter === "month") {
    const d = new Date(_today); d.setDate(1);
    return `${fmt(d)} – ${fmt(_today)}`;
  }
  return null;
}

function generateNotifs(reports, users, role, currentUser) {
  const notifs = [];
  if (!currentUser) return notifs;

  /*  Weekend check: do NOT send missing-report notifications if
     yesterday was Saturday (6) or Sunday (0)  those are days off.  */
  const yesterdayDow = _yesterday.getDay(); // 0=Sun, 1=Mon  6=Sat
  const yesterdayIsWeekend = yesterdayDow === 0 || yesterdayDow === 6;
  if (yesterdayIsWeekend) return notifs;

  if (role === "lead") {
    const myLeadId = currentUser.id;   // lead IS the current user
    const myEmps = users.filter(u => u.role === "employee" && u.leadId === myLeadId);
    myEmps.forEach(emp => {
      const submitted = reports.some(r => r.userId === emp.id && r.date === DEMO_YESTERDAY);
      if (!submitted) notifs.push({ id: `miss-emp-${emp.id}`, text: `${emp.name} did not submit a report for ${fmtDay(DEMO_YESTERDAY)}`, time: "Yesterday", read: false, icon: "⚠️", type: "missing" });
    });
  } else if (role === "admin") {
    const allLeads = users.filter(u => u.role === "lead");
    allLeads.forEach(lead => {
      const submitted = reports.some(r => r.userId === lead.id && r.date === DEMO_YESTERDAY);
      if (!submitted) notifs.push({ id: `miss-lead-${lead.id}`, text: `${lead.name} did not submit a report for ${fmtDay(DEMO_YESTERDAY)}`, time: "Yesterday", read: false, icon: "⚠️", type: "missing" });
    });
  }
  return notifs;
}

/*  UI PRIMITIVES  */
function Avatar({ initials, index = 0, size = 32, radius = 8, style = {} }) {
  const [a, b] = AVC[index % AVC.length];
  return (
    <div
      onMouseEnter={e => { e.currentTarget.style.transform = "scale(1.12)"; e.currentTarget.style.boxShadow = `0 0 0 3px ${a}33`; }}
      onMouseLeave={e => { e.currentTarget.style.transform = "none"; e.currentTarget.style.boxShadow = "none"; }}
      style={{ width: size, height: size, borderRadius: radius, background: `linear-gradient(135deg,${a},${b})`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: size * 0.32, fontWeight: 700, color: "#fff", flexShrink: 0, transition: "transform .2s cubic-bezier(.34,1.56,.64,1), box-shadow .2s ease", ...style }}>
      {initials}
    </div>
  );
}

function Badge({ label, color, bg }) {
  return <span style={{ fontSize: 10, padding: "3px 9px", borderRadius: 20, fontWeight: 600, fontFamily: MONO, background: bg || `${color}15`, color, border: `1px solid ${color}30` }}>{label}</span>;
}

function AccBadge({ status }) {
  const m = { active: [C.green, "Active"], inactive: [C.red, "Inactive"] };
  const [c, l] = m[status] || [C.muted, status];
  return <Badge label={l} color={c} />;
}

function RoleBadge({ role }) {
  const m = { admin: [C.amber, " Admin"], lead: [C.accent, " Lead"], employee: [C.green, " Employee"] };
  const [c, l] = m[role] || [C.muted, role];
  return <Badge label={l} color={c} />;
}

/*  STAT CARD  */
function useCountUp(target) {
  const num = typeof target === "number" ? target : parseInt(target);
  const isNum = !isNaN(num) && typeof target !== "string";
  const [display, setDisplay] = useState(isNum ? 0 : target);
  useEffect(() => {
    if (!isNum) { setDisplay(target); return; }
    let start = 0; const duration = 700; const startTime = performance.now();
    const step = now => {
      const p = Math.min((now - startTime) / duration, 1);
      const ease = 1 - Math.pow(1 - p, 3);
      setDisplay(Math.round(ease * num));
      if (p < 1) requestAnimationFrame(step);
    };
    requestAnimationFrame(step);
  }, [num, isNum, target]);
  return isNum ? display : target;
}

function StatCard({ icon, label, value, sub, color, trend, delay = "" }) {
  const [hovered, setHovered] = useState(false);
  const displayed = useCountUp(value);
  return (
    <div
      onMouseEnter={() => setHovered(true)}
      onMouseLeave={() => setHovered(false)}
      style={{ background: hovered ? C.cardHov : C.card, border: `1px solid ${hovered ? color + "55" : C.border}`, borderRadius: 14, padding: "20px 22px", position: "relative", overflow: "hidden", cursor: "default", transition: "transform .25s cubic-bezier(.34,1.56,.64,1), box-shadow .25s ease, border-color .2s ease, background .2s ease", transform: hovered ? "translateY(-4px)" : "none", boxShadow: hovered ? `0 16px 32px -12px ${color}66, 0 4px 10px -4px rgba(0,0,0,.06)` : "0 1px 2px rgba(0,0,0,.03)", animation: `wpFadeInUp .45s ease ${delay || "0s"} backwards` }}
    >
      <div style={{ position: "absolute", top: -18, right: -18, width: 90, height: 90, borderRadius: "50%", background: `${color}10`, transition: "transform .4s ease", transform: hovered ? "scale(1.3)" : "scale(1)" }} />
      <div style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", marginBottom: 14 }}>
        <div style={{ width: 42, height: 42, borderRadius: 11, background: `${color}18`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 19, transition: "transform .3s cubic-bezier(.34,1.56,.64,1)", transform: hovered ? "scale(1.1) rotate(-4deg)" : "none" }}>{icon}</div>
        {trend !== undefined && <span style={{ fontSize: 11, color: trend >= 0 ? C.green : C.red, background: trend >= 0 ? `${C.green}15` : `${C.red}15`, padding: "3px 8px", borderRadius: 20, fontFamily: MONO, fontWeight: 600 }}>{trend >= 0 ? "↗" : "↘"}{Math.abs(trend)}%</span>}
      </div>
      <div style={{ fontFamily: SYNE, fontSize: 30, fontWeight: 700, color: "#0A0A0A", marginBottom: 3 }}>{displayed}</div>
      <div style={{ fontSize: 14, fontWeight: 600, color: C.dim, marginBottom: 2 }}>{label}</div>
      {sub && <div style={{ fontSize: 12, color: C.muted, fontFamily: MONO }}>{sub}</div>}
      <div style={{ position: "absolute", bottom: 0, left: 0, right: 0, height: hovered ? 3 : 2, background: `linear-gradient(90deg,${color},transparent)`, opacity: hovered ? 1 : .65, transition: "height .25s ease, opacity .25s ease" }} />
    </div>
  );
}

/*  RECHARTS CUSTOM TOOLTIPS  */
const ChartTooltip = ({ active, payload, label }) => {
  if (!active || !payload?.length) return null;
  return (
    <div style={{ background: "#FFFFFF", border: `1px solid ${C.border}`, borderRadius: 7, padding: "8px 12px" }}>
      <p style={{ fontSize: 11, color: C.muted, fontFamily: MONO, marginBottom: 4 }}>{label}</p>
      {payload.map((p, i) => <p key={i} style={{ fontSize: 12, color: p.color || C.accent, fontFamily: MONO, fontWeight: 600 }}>{p.value}</p>)}
    </div>
  );
};

/*  DATE FILTER  */
function DateFilter({ filter, setFilter, customFrom, setCustomFrom, customTo, setCustomTo, options }) {
  const buttons = options || [["today","📅 Today"],["current_week","📆 Current Week"],["past_week","📅 Past Week"],["month","🗓️ Month"],["all","All Time"],["custom","✏️ Custom"]];
  return (
    <div style={{ display: "flex", gap: 7, alignItems: "center", flexWrap: "wrap" }}>
      {buttons.map(([k, l]) => (
        <button key={k} onClick={() => setFilter(k)}
          onMouseEnter={e => { if (filter !== k) { e.currentTarget.style.background = "rgba(59,130,246,.07)"; e.currentTarget.style.borderColor = `${C.accent}55`; e.currentTarget.style.color = C.dim; e.currentTarget.style.transform = "translateY(-1px)"; } }}
          onMouseLeave={e => { if (filter !== k) { e.currentTarget.style.background = "transparent"; e.currentTarget.style.borderColor = C.border; e.currentTarget.style.color = C.muted; e.currentTarget.style.transform = "none"; } }}
          style={{ padding: "6px 13px", borderRadius: 7, border: `1px solid ${filter === k ? C.accent : C.border}`, background: filter === k ? "rgba(59,130,246,.15)" : "transparent", color: filter === k ? C.accent : C.muted, fontSize: 11, fontWeight: 600, cursor: "pointer", transition: "all .15s", boxShadow: filter === k ? `0 2px 8px -2px ${C.accent}55` : "none" }}>
          {l}
        </button>
      ))}
      {filter === "custom" && (
        <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
          <input type="date" value={customFrom} onChange={e => setCustomFrom(e.target.value)} max={DEMO_TODAY}
            style={{ padding: "5px 10px", borderRadius: 7, border: `1px solid ${C.accent}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 11, outline: "none", fontFamily: MONO }} />
          <span style={{ fontSize: 11, color: C.muted, fontFamily: MONO }}></span>
          <input type="date" value={customTo} onChange={e => setCustomTo(e.target.value)} max={DEMO_TODAY}
            style={{ padding: "5px 10px", borderRadius: 7, border: `1px solid ${C.accent}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 11, outline: "none", fontFamily: MONO }} />
        </div>
      )}
    </div>
  );
}

/*  LOG TIME FORM (UPDATED)  */
/*
  Changes from original:
  - Header now shows "Log Time" title + user email (top right)
  - Added read-only Team Information field
  - Location changed from button grid to dropdown (with IW & MFS added)
  - Removed Start Time / End Time fields
  - Single "Minutes" input (manual entry only)
  - Field order: Team Info  Location  Project  Task  Minutes  Description  Submit
*/
function LogTimeForm({ user, users = [], addReport }) {
  // Resolve team info
  const teamName = user.team || "";
  const leadUser = users.find(u => u.id === user.leadId);
  const leadName = user.role === "lead" ? user.name : (leadUser?.name || "");
  const teamInfoText = `Team: ${teamName}   |   Lead: ${leadName}`;

  const blank = { project: "", jiraNo: "", task: "", locations: [], minutes: "", description: "", date: DEMO_TODAY };
  const [form, setForm]     = useState(blank);
  const [done, setDone]           = useState(false);
  const [submitting, setSubmitting] = useState(false);
  const [formErr, setFormErr]       = useState("");
  const [locOpen, setLocOpen] = useState(false);
  const locRef  = useRef(null);
  const projRef = useRef(null);

  /* Saved project names — stored per user in localStorage */
  const _projKey = `wp_projects_${user.id}`;
  const [savedProjects, setSavedProjects] = useState(() => {
    try { return JSON.parse(localStorage.getItem(`wp_projects_${user.id}`) || "[]"); }
    catch { return []; }
  });
  const [projOpen,      setProjOpen]      = useState(false);
  const [projHighlight, setProjHighlight] = useState(-1);
  const [projFlash,     setProjFlash]     = useState(null); // "saved" | "removed"

  const saveProject = name => {
    const updated = [...new Set([name, ...savedProjects])];
    setSavedProjects(updated);
    localStorage.setItem(_projKey, JSON.stringify(updated));
  };
  const removeProject = name => {
    const updated = savedProjects.filter(p => p !== name);
    setSavedProjects(updated);
    localStorage.setItem(_projKey, JSON.stringify(updated));
  };
  const handleSaveProject = () => {
    const name = form.project.trim();
    if (!name || savedProjects.includes(name)) return;
    saveProject(name);
    setProjFlash("saved");
    setTimeout(() => setProjFlash(null), 1800);
  };
  const handleRemoveProject = name => {
    removeProject(name);
    setProjFlash("removed");
    setTimeout(() => setProjFlash(null), 1500);
  };
  const handleProjectKeyDown = e => {
    if (projOpen && filteredProjects.length > 0) {
      if (e.key === "ArrowDown") { e.preventDefault(); setProjHighlight(i => Math.min(i + 1, filteredProjects.length - 1)); return; }
      if (e.key === "ArrowUp")   { e.preventDefault(); setProjHighlight(i => Math.max(i - 1, 0)); return; }
      if (e.key === "Enter" && projHighlight >= 0) {
        e.preventDefault();
        setForm(f => ({ ...f, project: filteredProjects[projHighlight] }));
        setProjOpen(false); setProjHighlight(-1); return;
      }
    }
    if (e.key === "Escape") { setProjOpen(false); setProjHighlight(-1); }
  };
  const projQuery       = form.project.trim().toLowerCase();
  const filteredProjects = savedProjects.filter(p => projQuery === "" || p.toLowerCase().includes(projQuery));
  const alreadySaved    = savedProjects.includes(form.project.trim());

  /* Close dropdowns on outside click */
  useEffect(() => {
    const handler = e => {
      if (locRef.current  && !locRef.current.contains(e.target))  setLocOpen(false);
      if (projRef.current && !projRef.current.contains(e.target)) setProjOpen(false);
    };
    document.addEventListener("mousedown", handler);
    return () => document.removeEventListener("mousedown", handler);
  }, []);

  const isLeave = form.locations.length === 1 && form.locations[0] === "Leave";

  /* Toggle a location in the multi-select. Leave is mutually exclusive. */
  const toggleLoc = loc => {
    setForm(f => {
      const cur = f.locations;
      /* Drop the auto "On Leave" default when leaving Leave mode (keeps custom text) */
      const clearLeaveDesc = d => (d === "On Leave" ? "" : d);
      if (loc === "Leave") {
        const turningOn = !cur.includes("Leave");
        return {
          ...f,
          /* Selecting Leave clears everything else */
          locations: turningOn ? ["Leave"] : [],
          /* Default description to "On Leave" (only when empty — still editable) */
          description: turningOn
            ? (f.description.trim() === "" ? "On Leave" : f.description)
            : clearLeaveDesc(f.description),
        };
      }
      /* Selecting a normal location clears Leave if present */
      const hadLeave = cur.includes("Leave");
      const without  = cur.filter(l => l !== "Leave");
      return {
        ...f,
        locations: without.includes(loc) ? without.filter(l => l !== loc) : [...without, loc],
        description: hadLeave ? clearLeaveDesc(f.description) : f.description,
      };
    });
  };

  const inp = { width: "100%", padding: "10px 13px", borderRadius: 8, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 13, outline: "none", boxSizing: "border-box" };
  const lbl = { fontSize: 10, fontWeight: 600, color: C.dim, display: "block", marginBottom: 5, fontFamily: MONO, letterSpacing: ".05em" };

  /* Per-location minutes: floor divide total by count */
  const totalMins   = parseInt(form.minutes) || 0;
  const locCount    = form.locations.length || 1;
  const minsPerLoc  = Math.floor(totalMins / locCount);

  const submit = async () => {
    if (form.locations.length === 0) { setFormErr("Please select at least one location."); return; }
    if (!isLeave && !form.task)      { setFormErr("Please select a task type."); return; }
    if (!form.description.trim())    { setFormErr("Please enter a description."); return; }
    /* Minutes are now required for Leave too (Time Off is still logged time) */
    if (!form.minutes || isNaN(totalMins) || totalMins < 1 || totalMins > 1440) {
      setFormErr("Please enter total minutes between 1 and 1440."); return;
    }
    setFormErr("");
    setSubmitting(true);

    /* Wait for ALL DB inserts to land before showing success.
       This prevents navigating away while inserts are in-flight,
       which was causing optimistic records and DB records to
       coexist and appear as duplicate cards. */
    try {
      await Promise.all(
        form.locations.map(loc =>
          addReport({
            userId:      user.id,
            userRole:    user.role,
            leadId:      user.leadId || user.id,
            name:        user.name  || "",
            email:       user.email || "",
            date:        form.date  || DEMO_TODAY,
            project:     isLeave ? "" : form.project,
            jiraNo:      isLeave ? "" : form.jiraNo,
            task:        isLeave ? "Time Off" : form.task,
            location:    loc,
            startTime:   "09:00",
            endTime:     "17:00",
            minutes:     minsPerLoc,
            description: form.description || (isLeave ? "Leave" : "Work logged"),
          })
        )
      );
    } catch (_) { /* toast is already shown by addReport on error */ }

    setSubmitting(false);
    setDone(true);
    setTimeout(() => { setDone(false); setForm(blank); }, 1600);
  };

  const locLabel = form.locations.length === 0
    ? "Select location(s)..."
    : form.locations.join(", ");

  return (
    <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 16, overflow: "hidden" }}>
      {/* Header */}
      <div style={{ padding: "14px 20px", borderBottom: `1px solid ${C.border}`, background: "linear-gradient(135deg,rgba(59,130,246,.08),rgba(99,102,241,.05))", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A" }}>⏱️ Log Time</div>
        <div style={{ textAlign: "right" }}>
          <div style={{ fontSize: 13, fontWeight: 600, color: C.dim, fontFamily: MONO }}>{user?.email || ""}</div>
          <div style={{ fontSize: 11, color: C.muted, fontFamily: MONO }}>{fmtDate(form.date)}</div>
        </div>
      </div>

      <div style={{ padding: "18px 20px", display: "flex", flexDirection: "column", gap: 14 }}>

        {/* Row 1 — Team Info + Date */}
        <div style={{ display: "grid", gridTemplateColumns: "3fr 2fr", gap: 12, alignItems: "start" }}>
          <div style={{ display: "flex", flexDirection: "column" }}>
            <label style={lbl}>TEAM INFORMATION</label>
            <div style={{ padding: "10px 13px", borderRadius: 8, border: `1px solid ${C.border}`, background: "#F5F1EC", color: C.dim, fontSize: 12, boxSizing: "border-box", fontFamily: MONO, cursor: "not-allowed", letterSpacing: ".02em", height: 42, display: "flex", alignItems: "center", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
              {teamInfoText}
            </div>
          </div>
          <div style={{ display: "flex", flexDirection: "column" }}>
            <label style={lbl}>DATE</label>
            <input type="date" value={form.date} max={DEMO_TODAY}
              onChange={e => { if (e.target.value) setForm(f => ({ ...f, date: e.target.value })); }}
              style={{ ...inp, fontFamily: MONO, cursor: "pointer", color: "#0A0A0A", height: 42, boxSizing: "border-box" }} />
          </div>
        </div>

        {/* Row 2 — Location multi-select + Task Type */}
        <div style={{ display: "grid", gridTemplateColumns: "3fr 2fr", gap: 12, alignItems: "start" }}>

          {/* Custom multi-select dropdown */}
          <div style={{ display: "flex", flexDirection: "column" }} ref={locRef}>
            <label style={lbl}>LOCATION <span style={{ color: C.accent, fontWeight: 400 }}>(multi-select)</span></label>
            <div style={{ position: "relative" }}>
              {/* Trigger */}
              <div onClick={() => setLocOpen(o => !o)}
                style={{ ...inp, height: 42, boxSizing: "border-box", cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "space-between", userSelect: "none",
                  border: `1px solid ${form.locations.length > 0 ? C.accent : C.border}`,
                  background: form.locations.length > 0 ? "rgba(59,130,246,.06)" : "#FAF7F4" }}>
                <span style={{ fontSize: 12, color: form.locations.length > 0 ? C.accent : C.muted, fontFamily: MONO, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                  {locLabel}
                </span>
                <span style={{ fontSize: 10, color: C.muted, marginLeft: 6, flexShrink: 0 }}>{locOpen ? "▲" : "▼"}</span>
              </div>

              {/* Dropdown panel */}
              {locOpen && (
                <div style={{ position: "absolute", top: "calc(100% + 4px)", left: 0, right: 0, zIndex: 50,
                  background: C.card, border: `1px solid ${C.border}`, borderRadius: 10, boxShadow: "0 8px 24px rgba(0,0,0,.12)", overflowY: "auto", maxHeight: 220 }}>
                  {LOG_LOC_OPTS.map(loc => {
                    const checked = form.locations.includes(loc);
                    const isLv    = loc === "Leave";
                    const disabledByLeave = !isLv && form.locations.includes("Leave");
                    const disabledByOther = isLv && form.locations.length > 0 && !form.locations.includes("Leave");
                    const disabled = disabledByLeave || disabledByOther;
                    return (
                      <div key={loc} onClick={() => !disabled && toggleLoc(loc)}
                        style={{ display: "flex", alignItems: "center", gap: 10, padding: "9px 14px",
                          cursor: disabled ? "not-allowed" : "pointer", opacity: disabled ? 0.35 : 1,
                          background: checked ? (isLv ? "rgba(245,158,11,.08)" : "rgba(59,130,246,.07)") : "transparent",
                          borderBottom: `1px solid ${C.border}` }}
                        onMouseEnter={e => { if (!disabled && !checked) e.currentTarget.style.background = "#F5F1EC"; }}
                        onMouseLeave={e => { e.currentTarget.style.background = checked ? (isLv ? "rgba(245,158,11,.08)" : "rgba(59,130,246,.07)") : "transparent"; }}>
                        <div style={{ width: 16, height: 16, borderRadius: 4, border: `2px solid ${checked ? (isLv ? C.amber : C.accent) : C.border2}`,
                          background: checked ? (isLv ? C.amber : C.accent) : "transparent", display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                          {checked && <span style={{ color: "#fff", fontSize: 10, lineHeight: 1 }}>✓</span>}
                        </div>
                        <span style={{ fontSize: 12, color: checked ? (isLv ? C.amber : C.accent) : "#0A0A0A", fontFamily: MONO, fontWeight: checked ? 600 : 400 }}>
                          {loc}
                        </span>
                      </div>
                    );
                  })}
                </div>
              )}
            </div>

            {/* Selected chips */}
            {form.locations.length > 0 && (
              <div style={{ display: "flex", flexWrap: "wrap", gap: 5, marginTop: 7 }}>
                {form.locations.map(loc => (
                  <span key={loc} onClick={() => toggleLoc(loc)}
                    style={{ display: "inline-flex", alignItems: "center", gap: 4, padding: "3px 9px", borderRadius: 20,
                      background: loc === "Leave" ? "rgba(245,158,11,.12)" : "rgba(59,130,246,.1)",
                      border: `1px solid ${loc === "Leave" ? C.amber + "50" : C.accent + "40"}`,
                      fontSize: 11, color: loc === "Leave" ? C.amber : C.accent, fontFamily: MONO, cursor: "pointer" }}>
                    {loc} <span style={{ fontSize: 10, opacity: .7 }}>×</span>
                  </span>
                ))}
              </div>
            )}
          </div>

          {/* Task Type — auto-set to "Time Off" (read-only) when on Leave */}
          <div style={{ display: "flex", flexDirection: "column" }}>
            <label style={lbl}>TASK TYPE</label>
            {isLeave ? (
              <select value="Time Off" disabled title="Automatically set to Time Off for Leave"
                style={{ ...inp, cursor: "not-allowed", appearance: "none", WebkitAppearance: "none", height: 42, boxSizing: "border-box", opacity: .85 }}>
                <option value="Time Off">{TICO["Time Off"] || ""} Time Off</option>
              </select>
            ) : (
              <select value={form.task} onChange={e => setForm(f => ({ ...f, task: e.target.value }))}
                style={{ ...inp, cursor: "pointer", appearance: "none", WebkitAppearance: "none", height: 42, boxSizing: "border-box" }}>
                <option value="">Select task type...</option>
                {TASK_OPTS.map(t => <option key={t} value={t}>{TICO[t] || ""} {t}</option>)}
              </select>
            )}
          </div>
        </div>

        {/* Leave notice */}
        {isLeave && (
          <div style={{ padding: "10px 14px", borderRadius: 8, background: "rgba(245,158,11,.08)", border: `1px solid ${C.amber}40`, fontSize: 11, color: C.amber, fontFamily: MONO }}>
            🏖️ Leave selected — Task is set to Time Off automatically. Enter Date, Minutes and Description.
          </div>
        )}

        {/* Multi-location split preview */}
        {!isLeave && form.locations.length > 1 && totalMins > 0 && (
          <div style={{ padding: "9px 14px", borderRadius: 8, background: "rgba(59,130,246,.06)", border: `1px solid ${C.accent}30`, fontSize: 11, color: C.accent, fontFamily: MONO }}>
            ⚡ {form.locations.length} locations × {minsPerLoc} min each = {form.locations.length * minsPerLoc} min total
            {form.locations.length * minsPerLoc < totalMins && ` (${totalMins - form.locations.length * minsPerLoc} min remainder dropped)`}
          </div>
        )}

        {/* Row 3 — Project + Jira (hidden for Leave) + Minutes (always shown) */}
        <div style={{ display: "grid", gridTemplateColumns: isLeave ? "1fr" : "2fr 1.4fr 1.2fr", gap: 12, alignItems: "start" }}>
          {!isLeave && (
            <>
              <div style={{ display: "flex", flexDirection: "column" }} ref={projRef}>
                <label style={lbl}>
                  PROJECT <span style={{ color: C.muted, fontWeight: 400 }}>(optional)</span>
                  {savedProjects.length > 0 && (
                    <span style={{ marginLeft: 7, fontSize: 9, color: C.accent, fontFamily: MONO }}>🔖 {savedProjects.length} saved</span>
                  )}
                </label>
                <div style={{ position: "relative" }}>
                  <input
                    type="text"
                    placeholder="Type project name…"
                    value={form.project}
                    onChange={e => { setForm(f => ({ ...f, project: e.target.value })); setProjOpen(true); setProjHighlight(-1); }}
                    onFocus={() => { setProjOpen(true); setProjHighlight(-1); }}
                    onKeyDown={handleProjectKeyDown}
                    style={{ ...inp, height: 42, boxSizing: "border-box", paddingRight: 58 }}
                  />

                  {/* Right-side icon row */}
                  <div style={{ position: "absolute", right: 8, top: "50%", transform: "translateY(-50%)", display: "flex", alignItems: "center", gap: 4 }}>
                    {/* 💾 Save button — only visible when there's unsaved text */}
                    {form.project.trim() && !alreadySaved && (
                      <span
                        onMouseDown={e => { e.preventDefault(); handleSaveProject(); }}
                        onMouseEnter={e => { e.currentTarget.style.opacity = "1"; e.currentTarget.style.transform = "scale(1.15)"; }}
                        onMouseLeave={e => { e.currentTarget.style.opacity = "0.65"; e.currentTarget.style.transform = "none"; }}
                        title="Save this project name for quick reuse"
                        style={{ fontSize: 14, cursor: "pointer", opacity: 0.65, transition: "opacity .15s, transform .15s cubic-bezier(.34,1.56,.64,1)", userSelect: "none" }}
                      >💾</span>
                    )}
                    {/* ✅ Already saved indicator */}
                    {alreadySaved && form.project.trim() && (
                      <span title="Already saved" style={{ fontSize: 12, opacity: 0.6, userSelect: "none" }}>✅</span>
                    )}
                    {/* 🔖 Toggle dropdown */}
                    <span
                      onMouseDown={e => { e.preventDefault(); setProjOpen(o => !o); setProjHighlight(-1); }}
                      onMouseEnter={e => { e.currentTarget.style.opacity = "1"; }}
                      onMouseLeave={e => { e.currentTarget.style.opacity = savedProjects.length > 0 ? "0.65" : "0.3"; }}
                      title={savedProjects.length > 0 ? "Show saved projects" : "No saved projects yet"}
                      style={{ fontSize: 13, cursor: "pointer", opacity: savedProjects.length > 0 ? 0.65 : 0.3, transition: "opacity .15s", userSelect: "none" }}
                    >🔖</span>
                  </div>

                  {/* Dropdown */}
                  {projOpen && (
                    <div style={{ position: "absolute", top: "calc(100% + 4px)", left: 0, right: 0, zIndex: 60, background: C.card, border: `1px solid ${C.border}`, borderRadius: 10, boxShadow: "0 10px 28px rgba(0,0,0,.13)", overflow: "hidden", animation: "wpFadeInUp .18s ease both" }}>
                      {filteredProjects.length === 0 ? (
                        <div style={{ padding: "14px 14px", fontSize: 11, color: C.muted, textAlign: "center", fontFamily: MONO }}>
                          {savedProjects.length === 0
                            ? <>No saved projects yet.<br /><span style={{ color: C.accent }}>Type a name and click 💾 to save it.</span></>
                            : "No matches — keep typing…"}
                        </div>
                      ) : (
                        filteredProjects.map((p, i) => (
                          <div key={p}
                            onMouseEnter={e => { setProjHighlight(i); }}
                            onMouseLeave={e => { setProjHighlight(-1); }}
                            style={{ display: "flex", alignItems: "center", padding: "9px 12px", borderBottom: `1px solid ${C.border}`, cursor: "pointer", background: projHighlight === i ? "rgba(59,130,246,.09)" : "transparent", transition: "background .1s", gap: 8 }}>
                            <span
                              onMouseDown={e => { e.preventDefault(); setForm(f => ({ ...f, project: p })); setProjOpen(false); setProjHighlight(-1); }}
                              style={{ flex: 1, fontSize: 12, color: projHighlight === i ? C.accent : "#0A0A0A", fontFamily: MONO, fontWeight: projHighlight === i ? 600 : 400, transition: "color .1s" }}
                            >{p}</span>
                            <span
                              onMouseDown={e => { e.preventDefault(); e.stopPropagation(); handleRemoveProject(p); }}
                              onMouseEnter={e => { e.currentTarget.style.color = C.red; e.currentTarget.style.transform = "scale(1.2)"; }}
                              onMouseLeave={e => { e.currentTarget.style.color = C.muted; e.currentTarget.style.transform = "none"; }}
                              title="Remove from saved"
                              style={{ fontSize: 15, color: C.muted, cursor: "pointer", lineHeight: 1, transition: "color .12s, transform .15s cubic-bezier(.34,1.56,.64,1)", flexShrink: 0 }}
                            >×</span>
                          </div>
                        ))
                      )}
                      <div style={{ padding: "6px 12px", fontSize: 9, color: C.muted, fontFamily: MONO, background: "#F5F1EC", borderTop: `1px solid ${C.border}` }}>
                        ↑↓ navigate &nbsp;·&nbsp; Enter to select &nbsp;·&nbsp; Esc to close
                      </div>
                    </div>
                  )}
                </div>

                {/* Flash confirmation */}
                {projFlash && (
                  <div style={{ marginTop: 4, fontSize: 10, fontFamily: MONO, fontWeight: 600, animation: "wpFadeInUp .2s ease both", color: projFlash === "saved" ? C.green : C.red }}>
                    {projFlash === "saved" ? "✓ Project saved!" : "✗ Project removed"}
                  </div>
                )}
              </div>
              <div style={{ display: "flex", flexDirection: "column" }}>
                <label style={lbl}>JIRA NO <span style={{ color: C.muted, fontWeight: 400 }}>(optional)</span></label>
                <input type="text" placeholder="e.g. ABC-123" value={form.jiraNo}
                  onChange={e => setForm(f => ({ ...f, jiraNo: e.target.value }))} style={{ ...inp, height: 42, boxSizing: "border-box" }} />
              </div>
            </>
          )}
          <div style={{ display: "flex", flexDirection: "column" }}>
            <label style={lbl}>MINUTES <span style={{ color: C.muted, fontWeight: 400 }}>(total)</span></label>
            <input type="number" placeholder="0–1440" value={form.minutes} min="1" max="1440"
              onChange={e => {
                const val = e.target.value;
                if (val === "" || (parseInt(val) >= 1 && parseInt(val) <= 1440)) setForm(f => ({ ...f, minutes: val }));
              }}
              style={{ ...inp, color: form.minutes ? (parseInt(form.minutes) > 1440 ? C.red : C.green) : "#0A0A0A", height: 42, boxSizing: "border-box" }} />
          </div>
        </div>

        {/* Row 4 — Description */}
        <div>
          <label style={lbl}>DESCRIPTION</label>
          <textarea rows={3} placeholder="What did you work on?" value={form.description}
            onChange={e => setForm(f => ({ ...f, description: e.target.value }))}
            style={{ ...inp, resize: "vertical", lineHeight: 1.5 }} />
        </div>

        {/* Error */}
        {formErr && (
          <div style={{ padding: "8px 12px", borderRadius: 7, background: "rgba(239,68,68,.08)", border: `1px solid ${C.red}30`, fontSize: 11, color: C.red, fontFamily: MONO }}>
            {formErr}
          </div>
        )}

        {/* Submit */}
        <button onClick={submit} disabled={done || submitting}
          onMouseEnter={e => { if (!done && !submitting) { e.currentTarget.style.transform = "translateY(-2px)"; e.currentTarget.style.boxShadow = `0 12px 26px -8px ${C.accent}99`; } }}
          onMouseLeave={e => { e.currentTarget.style.transform = "none"; e.currentTarget.style.boxShadow = "none"; }}
          style={{ padding: "12px", borderRadius: 9, border: "none", background: done ? C.green : GRAD_ACC, color: "#fff", fontSize: 13, fontWeight: 700, fontFamily: SYNE, cursor: (done || submitting) ? "not-allowed" : "pointer", transition: "all .3s", display: "flex", alignItems: "center", justifyContent: "center", gap: 7, opacity: submitting ? 0.75 : 1 }}>
          {done
            ? "✓ Logged Successfully!"
            : submitting
              ? `Saving${form.locations.length > 1 ? ` ${form.locations.length} reports` : ""}…`
              : form.locations.length > 1
                ? `⚡ Submit ${form.locations.length} Reports`
                : "Submit Report"}
        </button>
      </div>
    </div>
  );
}

/*  REPORTS TABLE  */
function ReportsTable({ reports, users = [], title = "📋 Work Reports", showReporter = true, onEdit, onRowClick }) {
  const rows = useMemo(() => reports.sort((a, b) => b.date.localeCompare(a.date)), [reports]);

  const TH = { padding: "10px 14px", textAlign: "left", fontSize: 10, fontWeight: 700,
               color: C.muted, fontFamily: MONO, letterSpacing: ".06em", whiteSpace: "nowrap",
               background: "#F5F1EC", borderBottom: `2px solid ${C.border}` };
  const TD = { padding: "10px 14px", fontSize: 11, verticalAlign: "middle" };

  return (
    <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, overflow: "hidden" }}>
      <div style={{ padding: "12px 18px", borderBottom: `1px solid ${C.border}`, display: "flex", gap: 10, alignItems: "center" }}>
        <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", flex: 1 }}>{title}</div>
        <span style={{ fontSize: 11, color: C.muted, fontFamily: MONO }}>{rows.length} entries</span>
      </div>

      <div style={{ overflowX: "auto", maxHeight: 400, overflowY: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse", tableLayout: "fixed" }}>
          <thead style={{ position: "sticky", top: 0, zIndex: 2 }}>
            <tr>
              <th style={{ ...TH, width: "10%" }}>DATE</th>
              {showReporter && <th style={{ ...TH, width: "18%" }}>REPORTER</th>}
              <th style={{ ...TH, width: "22%" }}>PROJECT</th>
              <th style={{ ...TH, width: "22%" }}>TASK</th>
              <th style={{ ...TH, width: "16%" }}>LOCATION</th>
              <th style={{ ...TH, width: "12%", textAlign: "right" }}>MIN</th>
            </tr>
          </thead>

          <tbody>
            {rows.map((r, i) => {
              const person = users.find(u => u.id === r.userId)
                || (r.email ? users.find(u => (u.email || "").toLowerCase() === r.email.toLowerCase()) : null);
              return (
                <tr key={r.id}
                  style={{ borderTop: `1px solid ${C.border}`, cursor: onRowClick ? "pointer" : "default" }}
                  onClick={() => onRowClick && onRowClick(r)}
                  onMouseEnter={e => { e.currentTarget.style.background = "rgba(59,130,246,.06)"; e.currentTarget.style.boxShadow = `inset 3px 0 0 ${C.accent}`; }}
                  onMouseLeave={e => { e.currentTarget.style.background = ""; e.currentTarget.style.boxShadow = ""; }}>

                  <td style={{ ...TD, color: C.muted, fontFamily: MONO, whiteSpace: "nowrap" }}>
                    {fmtDate(r.date)}
                  </td>

                  {showReporter && (
                    <td style={TD}>
                      {person && (
                        <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                          <Avatar initials={person.avatar || getInitials(person.name)} index={i} size={26} radius={6} />
                          <div>
                            <div style={{ fontSize: 11, fontWeight: 600, color: "#0A0A0A", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{person.name}</div>
                            <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, textTransform: "capitalize", marginTop: 1 }}>{r.userRole}</div>
                          </div>
                        </div>
                      )}
                    </td>
                  )}

                  <td style={{ ...TD, color: C.dim, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                    {r.project || <span style={{ color: C.border2 }}>—</span>}
                  </td>

                  <td style={TD}>
                    <span style={{ display: "inline-block", fontSize: 10, padding: "3px 10px", borderRadius: 5,
                                   background: "#1E293B", color: "#E2E8F0", fontFamily: MONO, whiteSpace: "nowrap",
                                   maxWidth: "100%", overflow: "hidden", textOverflow: "ellipsis" }}>
                      {r.task || "—"}
                    </span>
                  </td>

                  <td style={{ ...TD, color: C.muted, fontFamily: MONO, whiteSpace: "nowrap" }}>
                    {r.location || "—"}
                  </td>

                  <td style={{ ...TD, textAlign: "right", fontWeight: 700, color: C.dim, fontFamily: MONO, whiteSpace: "nowrap" }}>
                    {r.minutes}m
                  </td>

                  {onEdit && (
                    <td style={{ ...TD, textAlign: "center" }}>
                      {isReportEditable(r.date)
                        ? <button onClick={() => onEdit(r)} style={{ padding: "3px 10px", borderRadius: 5, border: `1px solid ${C.border}`, background: "transparent", color: C.muted, fontSize: 10, cursor: "pointer", fontFamily: MONO }}>Edit</button>
                        : <span style={{ fontSize: 10, color: C.border2, fontFamily: MONO }}>Locked</span>}
                    </td>
                  )}
                </tr>
              );
            })}
            {rows.length === 0 && (
              <tr><td colSpan={showReporter ? (onEdit ? 7 : 6) : (onEdit ? 6 : 5)}
                style={{ padding: "40px", textAlign: "center", color: C.muted, fontSize: 12, fontFamily: MONO }}>
                No reports found for this period
              </td></tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
}

/*  MISSING TRACKER  */
function MissingTracker({ emps, submitted, dateLabel, trackerDate, setTrackerDate, trackerReports = [] }) {
  const [sortMode, setSortMode] = useState("recent");
  const missing = emps.filter(e => !submitted.has(e.id));
  const present = emps.filter(e => submitted.has(e.id));

  const sortedEmps = useMemo(() => {
    const arr = [...emps];
    if (sortMode === "recent") {
      return arr.sort((a, b) => {
        const ra = trackerReports.find(r => r.userId === a.id);
        const rb = trackerReports.find(r => r.userId === b.id);
        const ta = ra?.submittedAt || ra?.date || "";
        const tb = rb?.submittedAt || rb?.date || "";
        if (!ta && !tb) return 0;
        if (!ta) return 1;
        if (!tb) return -1;
        return tb.localeCompare(ta);
      });
    } else {
      return arr.sort((a, b) => {
        const ra = trackerReports.find(r => r.userId === a.id);
        const rb = trackerReports.find(r => r.userId === b.id);
        return (rb?.minutes || 0) - (ra?.minutes || 0);
      });
    }
  }, [emps, sortMode, trackerReports]);

  return (
    <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, overflow: "hidden" }}>
      <div style={{ padding: "12px 18px", borderBottom: `1px solid ${C.border}`, display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 10 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A" }}>🔔 Report Status  {dateLabel}</div>
          {setTrackerDate && (
            <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
              <span style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>CHECK DATE:</span>
              <input
                type="date"
                value={trackerDate}
                onChange={e => setTrackerDate(e.target.value)}
                max={DEMO_TODAY}
                style={{ padding: "4px 9px", borderRadius: 6, border: `1px solid ${C.accent}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 11, outline: "none", fontFamily: MONO, cursor: "pointer" }}
              />
              {trackerDate !== DEMO_TODAY && (
                <button
                  onClick={() => setTrackerDate(DEMO_TODAY)}
                  title="Reset to today"
                  style={{ padding: "3px 8px", borderRadius: 5, border: `1px solid ${C.border}`, background: "transparent", color: C.muted, fontSize: 10, cursor: "pointer", fontFamily: MONO }}
                > Today</button>
              )}
            </div>
          )}
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
          <span title="Logged a full 8 hours on this day" style={{ fontSize: 11, padding: "3px 9px", borderRadius: 12, background: `${C.green}15`, color: C.green, fontFamily: MONO, border: `1px solid ${C.green}25` }}>✅ {present.length} done (8h)</span>
          <span title="Logged under 8 hours on this day" style={{ fontSize: 11, padding: "3px 9px", borderRadius: 12, background: `${C.red}15`, color: C.red, fontFamily: MONO, border: `1px solid ${C.red}25` }}>⚠️ {missing.length} missing</span>
          <select value={sortMode} onChange={e => setSortMode(e.target.value)}
            style={{ padding: "4px 9px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: C.dim, fontSize: 10, outline: "none", fontFamily: MONO, cursor: "pointer" }}>
            <option value="recent">🕘 By Recent</option>
            <option value="time">⏱️ By Time</option>
          </select>
        </div>
      </div>
      <div style={{ padding: "12px 18px", display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
        {sortedEmps.map((e, i) => {
          const has = submitted.has(e.id);
          const col = has ? C.green : C.red;
          return (
            <div key={e.id}
              onMouseEnter={ev => { ev.currentTarget.style.transform = "translateY(-2px)"; ev.currentTarget.style.boxShadow = `0 8px 20px -8px ${col}55`; ev.currentTarget.style.borderColor = `${col}55`; }}
              onMouseLeave={ev => { ev.currentTarget.style.transform = "none"; ev.currentTarget.style.boxShadow = "none"; ev.currentTarget.style.borderColor = `${col}30`; }}
              style={{ display: "flex", alignItems: "center", gap: 9, padding: "9px 12px", borderRadius: 9, border: `1px solid ${col}30`, background: has ? `${C.green}06` : `${C.red}06`, transition: "transform .2s cubic-bezier(.34,1.56,.64,1), box-shadow .2s ease, border-color .2s ease", cursor: "default" }}>
              <Avatar initials={e.avatar} index={i} size={28} radius={7} />
              <div style={{ flex: 1, minWidth: 0 }}>
                <div style={{ fontSize: 12, fontWeight: 600, color: "#0A0A0A", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{e.name}</div>
                <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{e.pos}</div>
              </div>
              <span style={{ fontSize: 12, flexShrink: 0 }}>{has ? "✅" : "⚠️"}</span>
            </div>
          );
        })}
        {emps.length === 0 && <div style={{ gridColumn: "1/-1", textAlign: "center", padding: "20px", color: C.muted, fontSize: 12 }}>No employees in this team</div>}
      </div>
    </div>
  );
}

/*  LEAD CARD  */
function LeadCard({ lead, reports, users = [] }) {
  const [hovered, setHovered] = useState(false);
  const teamEmps = users.filter(u => u.role === "employee" && u.leadId === lead.id);
  const todayReports = reports ? reports.filter(r => r.leadId === lead.id && r.date === DEMO_TODAY) : [];
  const reportedIds = new Set(todayReports.map(r => r.userId));
  const reported = teamEmps.filter(e => reportedIds.has(e.id)).length;
  const pct = teamEmps.length ? Math.round((reported / teamEmps.length) * 100) : 0;
  return (
    <div onMouseEnter={() => setHovered(true)} onMouseLeave={() => setHovered(false)}
      style={{ background: hovered ? C.cardHov : C.card, border: `1px solid ${hovered ? lead.color + "55" : C.border}`, borderRadius: 14, overflow: "hidden", transition: "all .2s" }}>
      <div style={{ height: 4, background: lead.color }} />
      <div style={{ padding: "16px 18px" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 12 }}>
          <div style={{ width: 40, height: 40, borderRadius: 11, background: `${lead.color}20`, border: `1px solid ${lead.color}40`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 13, fontWeight: 700, color: lead.color }}>{lead.avatar}</div>
          <div>
            <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A" }}>{lead.team} Team</div>
            <div style={{ fontSize: 10, color: C.muted }}>Lead: {lead.name}</div>
          </div>
        </div>
        <div style={{ display: "flex", gap: 6, marginBottom: 12, flexWrap: "wrap" }}>
          {teamEmps.map(e => (
            <div key={e.id} title={e.name}
              style={{ width: 28, height: 28, borderRadius: 7, background: `${lead.color}20`, border: `1px solid ${lead.color}40`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 9, fontWeight: 700, color: lead.color, opacity: reportedIds.has(e.id) ? 1 : .5 }}>
              {e.avatar}
            </div>
          ))}
        </div>
        <div style={{ display: "flex", justifyContent: "space-between", fontSize: 10, color: C.muted, marginBottom: 6 }}>
          <span> {teamEmps.length} members</span>
          <span style={{ color: pct === 100 ? C.green : C.amber }}> {reported}/{teamEmps.length} today</span>
        </div>
        <div style={{ height: 4, background: C.border, borderRadius: 2 }}>
          <div style={{ height: "100%", width: `${pct}%`, background: `linear-gradient(90deg,${lead.color},${lead.color}99)`, borderRadius: 2, transition: "width .5s" }} />
        </div>
        <div style={{ textAlign: "right", fontSize: 9, color: C.muted, fontFamily: MONO, marginTop: 3 }}>{pct}% reported today</div>
      </div>
    </div>
  );
}

/*  EMP TABLE  */
function EmpTable({ employees, leads = [], showLead = true, onClickEmployee }) {
  const [q, setQ] = useState(""); const [sf, setSf] = useState("all"); const [pg, setPg] = useState(1);
  const PER = 6;
  const filtered = useMemo(() => employees.filter(e =>
    (e.name.toLowerCase().includes(q.toLowerCase()) || e.email.toLowerCase().includes(q.toLowerCase()) || e.team.toLowerCase().includes(q.toLowerCase()))
    && (sf === "all" || e.status === sf)
  ), [employees, q, sf]);
  const pages = Math.max(1, Math.ceil(filtered.length / PER));
  const rows = filtered.slice((pg - 1) * PER, pg * PER);
  const inputS = { padding: "7px 11px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none" };
  return (
    <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, overflow: "hidden" }}>
      <div style={{ padding: "12px 18px", borderBottom: `1px solid ${C.border}`, display: "flex", gap: 9, alignItems: "center", flexWrap: "wrap" }}>
        <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", flex: 1 }}> Employee Directory</div>
        <input type="text" placeholder=" Search..." value={q} onChange={e => { setQ(e.target.value); setPg(1); }} style={{ ...inputS, width: 200 }} />
        <select value={sf} onChange={e => { setSf(e.target.value); setPg(1); }} style={inputS}>
          <option value="all">All Status</option><option value="active">Active</option><option value="inactive">Inactive</option>
        </select>
      </div>
      <div style={{ overflowX: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse" }}>
          <thead><tr style={{ background: "#F5F1EC" }}>
            {["Employee", "Team", "Position", showLead && "Team Lead", "Status"].filter(Boolean).map(h => (
              <th key={h} style={{ padding: "8px 14px", textAlign: "left", fontSize: 10, fontWeight: 600, color: C.muted, fontFamily: MONO, letterSpacing: ".05em", whiteSpace: "nowrap" }}>{h.toUpperCase()}</th>
            ))}
          </tr></thead>
          <tbody>
            {rows.map((emp, i) => {
              const lead = leads.find(l => l.id === (emp.leadId || emp.lead));
              return (
                <tr key={emp.id} style={{ borderTop: `1px solid ${C.border}` }}>
                  <td style={{ padding: "10px 14px" }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 9 }}>
                      <Avatar initials={emp.avatar} index={(pg - 1) * PER + i} size={30} radius={8} />
                      <div>
                        <button
                          onClick={() => onClickEmployee && onClickEmployee(emp)}
                          style={{ background: "none", border: "none", padding: 0, fontSize: 12, fontWeight: 600, color: onClickEmployee ? C.accent : C.text, cursor: onClickEmployee ? "pointer" : "default", textDecoration: onClickEmployee ? "underline" : "none", textUnderlineOffset: 2 }}
                        >{emp.name}</button>
                        <div style={{ fontSize: 12, color: C.dim, fontFamily: MONO }}>{emp.email}</div>
                      </div>
                    </div>
                  </td>
                  <td style={{ padding: "10px 14px", fontSize: 12, color: C.dim }}>{emp.team}</td>
                  <td style={{ padding: "10px 14px", fontSize: 11, color: C.muted, fontFamily: MONO }}>{emp.pos}</td>
                  {showLead && <td style={{ padding: "10px 14px" }}>
                    {lead && <div style={{ display: "flex", alignItems: "center", gap: 5 }}>
                      <div style={{ width: 20, height: 20, borderRadius: 5, background: `${lead.color}25`, border: `1px solid ${lead.color}50`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 7, fontWeight: 700, color: lead.color }}>{lead.avatar}</div>
                      <span style={{ fontSize: 11, color: C.muted }}>{lead.name}</span>
                    </div>}
                  </td>}
                  <td style={{ padding: "10px 14px" }}><AccBadge status={emp.status} /></td>
                </tr>
              );
            })}
            {rows.length === 0 && <tr><td colSpan="5" style={{ padding: "32px", textAlign: "center", color: C.muted, fontSize: 12 }}>No employees found</td></tr>}
          </tbody>
        </table>
      </div>
      {pages > 1 && (
        <div style={{ padding: "9px 18px", borderTop: `1px solid ${C.border}`, display: "flex", alignItems: "center", justifyContent: "space-between" }}>
          <span style={{ fontSize: 11, color: C.muted, fontFamily: MONO }}>{filtered.length} employees</span>
          <div style={{ display: "flex", gap: 4 }}>
            {Array.from({ length: pages }, (_, i) => i + 1).map(p => (
              <button key={p} onClick={() => setPg(p)} style={{ width: 26, height: 26, borderRadius: 6, border: `1px solid ${p === pg ? C.accent : C.border}`, background: p === pg ? "rgba(59,130,246,.15)" : "transparent", color: p === pg ? C.accent : C.muted, fontSize: 11, fontFamily: MONO, cursor: "pointer" }}>{p}</button>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

/*  ADMIN DASHBOARD  */
function AdminDashboard({ user, reports, users }) {
  const todayReports = reports.filter(r => r.date === DEMO_TODAY);
  const todayReporterIds = new Set(todayReports.map(r => r.userId));
  const allEmployees = users.filter(u => u.role === "employee");
  const reportedEmpCount = allEmployees.filter(e => todayReporterIds.has(e.id)).length;
  const totalMinsToday = todayReports.reduce((s, r) => s + r.minutes, 0);

  /*  Lead report status tracker  */
  const [leadTrackerDate, setLeadTrackerDate] = useState(DEMO_TODAY);
  const allLeads         = users.filter(u => u.role === "lead");
  const leadTrackerReps  = reports.filter(r => r.date === leadTrackerDate && allLeads.some(l => l.id === r.userId));
  const leadSubmittedIds = fullDayUserIds(leadTrackerReps); // "done" = logged a full 8h that day
  const leadTrackerLabel = leadTrackerDate === DEMO_TODAY ? "Today" : leadTrackerDate;

  /*  Dynamic current Mon-Sun week dates  */
  const weekStart = new Date(_today);
  const dow = _today.getDay(); // 0=Sun..6=Sat
  weekStart.setDate(_today.getDate() - (dow === 0 ? 6 : dow - 1));
  const weekDates  = Array.from({ length: 7 }, (_, i) => { const d = new Date(weekStart); d.setDate(weekStart.getDate() + i); return _fmt(d); });
  const weekLabels = ["Mon","Tue","Wed","Thu","Fri","Sat","Sun"];
  const weekData = weekLabels.map((label, i) => ({ day: label, reports: reports.filter(r => r.date === weekDates[i]).length }));

  /*  Team Distribution from live users state  */
  const allTeams = [...new Set(allEmployees.map(u => u.team).filter(Boolean))].sort();
  const teamData = allTeams.map(team => ({ name: team, value: allEmployees.filter(u => u.team === team).length }));
  /* 10 distinct, well-separated hues so teams never share a colour (teams are
     dynamic, so we cycle a wide palette rather than hard-code per name). */
  const TEAM_COLORS = ["#3B82F6", "#10B981", "#EC4899", "#F59E0B", "#06B6D4", "#8B5CF6", "#84CC16", "#EF4444", "#14B8A6", "#F97316"];

  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 20 }}>
      <div style={{ background: "linear-gradient(135deg,rgba(245,158,11,.1),rgba(239,68,68,.07))", border: `1px solid ${C.border}`, borderRadius: 14, padding: "20px 26px", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 21, fontWeight: 700, color: "#0A0A0A" }}>{getGreeting()}, {user.name.split(" ")[0]}!</div>
          <div style={{ fontSize: 13, color: C.muted, marginTop: 4 }}>Here's your complete organizational overview for {fmtDay(DEMO_TODAY)}.</div>
        </div>
        <div style={{ fontSize: 52 }}>🏢</div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 14 }}>
        <StatCard icon="👥" label="Team Leads"      value={users.filter(u => u.role === "lead").length}     sub="Active leads"           color={C.accent}  trend={0} />
        <StatCard icon="💼" label="Total Employees" value={allEmployees.length}                              sub="Across all teams"       color={C.accent2} trend={12} />
        <StatCard icon="📋" label="Reports Today"   value={`${reportedEmpCount}/${allEmployees.length}`}    sub="Employees submitted"    color={C.amber} />
        <StatCard icon="⏱️"  label="Hours Today"    value={fmtMins(totalMinsToday)}           sub="Org-wide logged"        color={C.cyan} />
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr", gap: 16 }}>
        <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, padding: "16px 18px" }}>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>📈 Daily Report Activity</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 12 }}>Reports submitted per day  this week</div>
          <ResponsiveContainer width="100%" height={170}>
            <LineChart data={weekData}>
              <CartesianGrid strokeDasharray="3 3" stroke={C.border} />
              <XAxis dataKey="day" tick={{ fill: C.muted, fontSize: 10, fontFamily: MONO }} axisLine={{ stroke: C.border }} />
              <YAxis allowDecimals={false} tick={{ fill: C.muted, fontSize: 10, fontFamily: MONO }} axisLine={{ stroke: C.border }} />
              <Tooltip content={<ChartTooltip />} />
              <Line type="monotone" dataKey="reports" stroke={C.accent} strokeWidth={2} dot={{ fill: C.accent, r: 3 }} />
            </LineChart>
          </ResponsiveContainer>
        </div>
        <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, padding: "16px 18px" }}>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>🥧 Team Distribution</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 10 }}>Employees per team</div>
          <ResponsiveContainer width="100%" height={280}>
            <PieChart margin={{ top: 8, bottom: 0, left: 0, right: 0 }}>
              <Pie data={teamData} cx="50%" cy="38%" innerRadius={46} outerRadius={68} dataKey="value">
                {teamData.map((_, i) => <Cell key={i} fill={TEAM_COLORS[i % TEAM_COLORS.length]} />)}
              </Pie>
              <Tooltip content={<ChartTooltip />} />
              <Legend iconType="circle" iconSize={8} verticalAlign="bottom" align="center" wrapperStyle={{ paddingTop: 12, fontSize: 11, lineHeight: "20px" }} formatter={v => <span style={{ color: C.dim, fontSize: 11 }}>{v}</span>} />
            </PieChart>
          </ResponsiveContainer>
        </div>
      </div>

      <div>
        <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 12 }}>🏢 Organisation Hierarchy</div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill,minmax(260px,1fr))", gap: 14 }}>
          {users.filter(u => u.role === "lead").map((l, i) => (
            <LeadCard key={l.id} lead={{ ...l, color: TEAM_COLORS[i % TEAM_COLORS.length] }} reports={reports} users={users} />
          ))}
          {users.filter(u => u.role === "lead").length === 0 && (
            <div style={{ color: C.muted, fontSize: 12, fontFamily: MONO, padding: 20 }}>No leads found.</div>
          )}
        </div>
      </div>

      {/*  Leads Report Status tracker  */}
      <div>
        <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 12 }}>📋 Leads Report Status</div>
        <MissingTracker
          emps={allLeads.map(l => ({ ...l, pos: l.pos || "Team Lead" }))}
          submitted={leadSubmittedIds}
          dateLabel={leadTrackerLabel}
          trackerDate={leadTrackerDate}
          setTrackerDate={setLeadTrackerDate}
          trackerReports={leadTrackerReps}
        />
      </div>

      <ReportsTable reports={todayReports} users={users} title=" Today's Submissions" showReporter={true} />
    </div>
  );
}

/*  LEAD DASHBOARD (UPDATED) 
   Changes:
   - LogTimeForm moved to top (highest priority, immediately after banner)
   - Removed LogTimeForm from the 2-column grid
   - Left grid panel (chart + team status) now spans full width
*/
function LeadDashboard({ user, reports, users = [], addReport, editReport }) {
  const leadId = user.id;                                         // lead IS the current user
  const myEmps = users.filter(u => u.role === "employee" && u.leadId === user.id);
  const todayReports = reports.filter(r => r.leadId === leadId && r.date === DEMO_TODAY);
  const todayIds = new Set(todayReports.map(r => r.userId));
  const reportedCount = myEmps.filter(e => todayIds.has(e.id)).length;
  const totalMins = todayReports.reduce((s, r) => s + r.minutes, 0);

  /* "Missing Today" uses the SAME rule as Team Reports' Missing card so the two
     screens agree: active members (lead + employees) who logged under 8h today.
     Weekends require no hours, so nobody is "missing" on Sat/Sun. */
  const todayIsWeekday = _today.getDay() !== 0 && _today.getDay() !== 6;
  const minsTodayByUser = useMemo(() => {
    const m = {};
    todayReports.forEach(r => { m[r.userId] = (m[r.userId] || 0) + (parseInt(r.minutes) || 0); });
    return m;
  }, [todayReports]);
  const scopeMembers = useMemo(() => [user, ...myEmps].filter(m => m.status !== "inactive"), [user, myEmps]);
  const missingToday = todayIsWeekday
    ? scopeMembers.filter(m => (minsTodayByUser[m.id] || 0) < REQUIRED_DAILY_MINS).length
    : 0;
  /*  Dynamic current Mon-Sun week dates (same logic as AdminDashboard)  */
  const leadWeekStart = new Date(_today);
  const leadDow = _today.getDay(); // 0=Sun..6=Sat
  leadWeekStart.setDate(_today.getDate() - (leadDow === 0 ? 6 : leadDow - 1));
  const leadWeekDates = Array.from({ length: 7 }, (_, i) => { const d = new Date(leadWeekStart); d.setDate(leadWeekStart.getDate() + i); return _fmt(d); });
  const weekData = ["Mon","Tue","Wed","Thu","Fri","Sat","Sun"].map((l, i) => ({ day: l, reports: reports.filter(r => r.leadId === leadId && r.date === leadWeekDates[i]).length }));

  /* Edit state for team reports table */

  const inpE = { width: "100%", padding: "7px 10px", borderRadius: 6, border: `1px solid ${C.border}`, background: "#F8F5F0", color: "#0A0A0A", fontSize: 11, outline: "none", boxSizing: "border-box" };



  /* Edit state for lead's own submissions (My Recent Submissions section) */
  const [leadEditId, setLeadEditId] = useState(null);
  const [leadEditForm, setLeadEditForm] = useState({});
  const [submissionDate, setSubmissionDate] = useState("");
  const myOwnReports = useMemo(() => reports.filter(r => r.userId === user.id).sort((a, b) => b.date.localeCompare(a.date)), [reports, user.id]);
  /* 30-day edit window lower bound (matches EDIT_CUTOFF_DAYS) */
  const editMinDate = useMemo(() => { const d = new Date(_today); d.setDate(d.getDate() - EDIT_CUTOFF_DAYS); return _fmt(d); }, []);
  const displayedReports = submissionDate ? myOwnReports.filter(r => r.date === submissionDate) : myOwnReports.slice(0, 10);

  const startLeadEdit = (r) => {
    setLeadEditId(r.id);
    setLeadEditForm({ project: r.project || "", jiraNo: r.jiraNo || "", task: r.task || "", location: r.location || "", minutes: String(r.minutes || ""), description: r.description || "", date: r.date || DEMO_TODAY });
  };
  const saveLeadEdit = (id) => {
    if (editReport) editReport(id, { project: leadEditForm.project, jiraNo: leadEditForm.jiraNo, task: leadEditForm.task, location: leadEditForm.location, minutes: parseInt(leadEditForm.minutes) || 0, description: leadEditForm.description, date: leadEditForm.date });
    setLeadEditId(null);
  };

  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 20 }}>
      {/* Banner */}
      <div style={{ background: "linear-gradient(135deg,rgba(59,130,246,.12),rgba(99,102,241,.07))", border: `1px solid ${C.border}`, borderRadius: 14, padding: "20px 26px", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 21, fontWeight: 700, color: "#0A0A0A" }}>Welcome back, {user.name.split(" ")[0]}! </div>
          <div style={{ fontSize: 13, color: C.muted, marginTop: 4 }}>{user.team} Team Lead  {myEmps.length} members  {fmtDay(DEMO_TODAY)}</div>
        </div>
        <div style={{ fontSize: 52 }}>👥</div>
      </div>

      {/* Stats */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 14 }}>
        <StatCard icon="👥" label="Team Members"  value={myEmps.length}                       sub="Direct reports"    color={C.accent} trend={0} />
        <StatCard icon="✅" label="Reported Today" value={`${reportedCount}/${myEmps.length}`} sub="Submissions today" color={C.green}  trend={0} />
        <StatCard icon="⚠️" label="Missing Today"  value={missingToday}                        sub="Under 8h logged today" color={C.red}    trend={0} />
        <StatCard icon="⏱️"  label="Team Hours"    value={fmtMins(totalMins)}    sub="Logged today"      color={C.cyan}   trend={0} />
      </div>

      {/* Team Activity chart + today's status  now full width (LogTimeForm removed from grid) */}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, padding: "16px 18px", display: "flex", flexDirection: "column", gap: 14 }}>
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>📈 Team Activity  This Week</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 10 }}>Reports submitted per day</div>
          <ResponsiveContainer width="100%" height={160}>
            <BarChart data={weekData}>
              <CartesianGrid strokeDasharray="3 3" stroke={C.border} />
              <XAxis dataKey="day" tick={{ fill: C.muted, fontSize: 10, fontFamily: MONO }} axisLine={{ stroke: C.border }} />
              <YAxis tick={{ fill: C.muted, fontSize: 10, fontFamily: MONO }} axisLine={{ stroke: C.border }} />
              <Tooltip content={<ChartTooltip />} />
              <Bar dataKey="reports" fill={C.accent} radius={[4, 4, 0, 0]} />
            </BarChart>
          </ResponsiveContainer>
        </div>
        <div style={{ display: "flex", flexDirection: "column", gap: 7 }}>
          <div style={{ fontFamily: SYNE, fontSize: 11, fontWeight: 700, color: C.dim, marginBottom: 2 }}>TODAY'S STATUS</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(2,1fr)", gap: 7 }}>
            {myEmps.map((emp, i) => {
              const empTodayCount = todayReports.filter(r => r.userId === emp.id).length;
              const has = todayIds.has(emp.id);
              return (
                <div key={emp.id} style={{ display: "flex", alignItems: "center", gap: 9 }}>
                  <Avatar initials={emp.avatar} index={i} size={26} radius={7} />
                  <div style={{ flex: 1 }}>
                    <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 2 }}>
                      <span style={{ fontSize: 11, fontWeight: 600, color: "#0A0A0A" }}>{emp.name}</span>
                      <span style={{ fontSize: 10, color: has ? C.green : C.amber, fontFamily: MONO }}>{has ? ` ${empTodayCount} entr${empTodayCount === 1 ? "y" : "ies"}` : " Pending"}</span>
                    </div>
                    <div style={{ height: 3, background: C.border, borderRadius: 2 }}>
                      <div style={{ height: "100%", width: has ? "100%" : "0%", background: GRAD_ACC, borderRadius: 2, transition: "width .6s ease" }} />
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      </div>

      {/* Edit modal for report (inline overlay) */}
      
      

      {/*  Lead's Own Recent Submissions  */}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 16, overflow: "hidden" }}>
        <div style={{ padding: "16px 20px", borderBottom: `1px solid ${C.border}`, display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 10 }}>
          <div>
            <div style={{ fontFamily: SYNE, fontSize: 18, fontWeight: 700, color: "#0A0A0A" }}>
              {submissionDate ? `📅 Showing entries on ${fmtDate(submissionDate)}` : "📋 My Recent Submissions"}
            </div>
            {!submissionDate && (
              <div style={{ fontSize: 13, color: C.muted, fontFamily: MONO, marginTop: 3 }}>Last 10 entries · click ✎ to edit</div>
            )}
          </div>
          <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 7, background: "#F5F1EC", border: `1px solid ${C.border}`, borderRadius: 8, padding: "7px 14px" }}>
              <span style={{ fontSize: 15, color: C.muted, fontFamily: MONO }}>📅</span>
              <input
                type="date"
                value={submissionDate}
                min={editMinDate}
                max={DEMO_TODAY}
                onChange={e => { setSubmissionDate(e.target.value); setLeadEditId(null); }}
                style={{ border: "none", background: "transparent", fontSize: 14, color: "#0A0A0A", outline: "none", fontFamily: MONO, cursor: "pointer" }}
                title="Pick a date to view/edit reports (within last 30 days)"
              />
            </div>
            {submissionDate && (
              <button
                onClick={() => { setSubmissionDate(""); setLeadEditId(null); }}
                style={{ padding: "7px 15px", borderRadius: 7, border: `1px solid ${C.border}`, background: "transparent", color: C.muted, fontSize: 13, fontWeight: 600, cursor: "pointer", fontFamily: MONO }}
                title="Clear date filter — show recent entries">
                ✕ Clear
              </button>
            )}
          </div>
        </div>
        <div style={{ padding: "14px 16px", display: "flex", flexDirection: "column", gap: 10, maxHeight: 460, overflowY: "auto" }}>
          {displayedReports.length === 0 && (
            <div style={{ textAlign: "center", padding: "32px", color: C.muted, fontSize: 14, fontFamily: MONO }}>
              {submissionDate ? `No entries logged on ${fmtDate(submissionDate)}.` : "No reports submitted yet. Use Log Time to add entries."}
            </div>
          )}
          {displayedReports.map(r => (
            leadEditId === r.id ? (
              <div key={r.id} style={{ background: "#F5F1EC", border: `1px solid ${C.accent}40`, borderRadius: 10, padding: "16px 18px" }}>
                <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 14 }}>
                  <div style={{ fontSize: 15, fontWeight: 700, color: C.accent, fontFamily: MONO }}>✎ Editing · {fmtDate(r.date)}</div>
                  <button onClick={() => setLeadEditId(null)} style={{ background: "transparent", border: "none", color: C.muted, fontSize: 20, cursor: "pointer", padding: 2 }}>×</button>
                </div>
                <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr 1fr", gap: 12 }}>
                    <div><div style={{ fontSize: 12, color: C.muted, fontFamily: MONO, marginBottom: 5 }}>PROJECT</div><input type="text" value={leadEditForm.project} onChange={e => setLeadEditForm(f => ({ ...f, project: e.target.value }))} style={inpE} /></div>
                    <div><div style={{ fontSize: 12, color: C.muted, fontFamily: MONO, marginBottom: 5 }}>JIRA NO</div><input type="text" value={leadEditForm.jiraNo || ""} onChange={e => setLeadEditForm(f => ({ ...f, jiraNo: e.target.value }))} style={inpE} /></div>
                    <div><div style={{ fontSize: 12, color: C.muted, fontFamily: MONO, marginBottom: 5 }}>LOCATION</div><select value={leadEditForm.location} onChange={e => setLeadEditForm(f => ({ ...f, location: e.target.value }))} style={inpE}>{LOG_LOC_OPTS.map(l => <option key={l} value={l}>{FL[l] || ""} {l}</option>)}</select></div>
                    <div><div style={{ fontSize: 12, color: C.muted, fontFamily: MONO, marginBottom: 5 }}>DATE</div><input type="date" value={leadEditForm.date} onChange={e => setLeadEditForm(f => ({ ...f, date: e.target.value }))} max={DEMO_TODAY} style={{ ...inpE, cursor: "pointer", fontFamily: MONO }} /></div>
                  </div>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                    <div><div style={{ fontSize: 12, color: C.muted, fontFamily: MONO, marginBottom: 5 }}>TASK</div><select value={leadEditForm.task} onChange={e => setLeadEditForm(f => ({ ...f, task: e.target.value }))} style={inpE}>{TASK_OPTS.map(t => <option key={t} value={t}>{TICO[t] || ""} {t}</option>)}</select></div>
                    <div><div style={{ fontSize: 12, color: C.muted, fontFamily: MONO, marginBottom: 5 }}>MINUTES</div><input type="number" value={leadEditForm.minutes} onChange={e => setLeadEditForm(f => ({ ...f, minutes: e.target.value }))} style={inpE} /></div>
                  </div>
                  <div><div style={{ fontSize: 12, color: C.muted, fontFamily: MONO, marginBottom: 5 }}>DESCRIPTION</div><textarea rows={2} value={leadEditForm.description} onChange={e => setLeadEditForm(f => ({ ...f, description: e.target.value }))} style={{ ...inpE, resize: "vertical", lineHeight: 1.6 }} /></div>
                  <div style={{ display: "flex", gap: 10, marginTop: 2 }}>
                    <button onClick={() => setLeadEditId(null)} style={{ flex: 1, padding: "11px", borderRadius: 7, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 14, fontWeight: 600, cursor: "pointer" }}>Cancel</button>
                    <button onClick={() => saveLeadEdit(r.id)} style={{ flex: 2, padding: "11px", borderRadius: 7, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 14, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>💾 Save Changes</button>
                  </div>
                </div>
              </div>
            ) : (
              <div key={r.id} style={{ background: "#F5F1EC", border: `1px solid ${C.border}`, borderRadius: 10, padding: "15px 18px" }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 7 }}>
                  <div style={{ fontSize: 16, fontWeight: 700, color: "#0A0A0A" }}>{r.project || r.task || "Work Entry"}</div>
                  <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
                    <span style={{ fontSize: 15, color: C.cyan, fontFamily: MONO, fontWeight: 700 }}>{r.minutes}m</span>
                    <button onClick={() => startLeadEdit(r)}
                      disabled={!isReportEditable(r.date)}
                      style={{ padding: "5px 14px", borderRadius: 6, border: `1px solid ${C.border}`, background: "transparent", color: isReportEditable(r.date) ? C.muted : C.border, fontSize: 13, cursor: isReportEditable(r.date) ? "pointer" : "not-allowed", fontFamily: MONO, transition: "all .13s" }}
                      title={isReportEditable(r.date) ? "Edit report" : "Reports older than 30 days cannot be edited"}
                      onMouseEnter={e => { if (isReportEditable(r.date)) { e.currentTarget.style.borderColor = C.accent; e.currentTarget.style.color = C.accent; } }}
                      onMouseLeave={e => { e.currentTarget.style.borderColor = C.border; e.currentTarget.style.color = isReportEditable(r.date) ? C.muted : C.border; }}>
                      {isReportEditable(r.date) ? "✎ Edit" : "🔒 Locked"}</button>
                  </div>
                </div>
                <div style={{ fontSize: 13, color: C.muted, fontFamily: MONO, marginBottom: 8 }}>{fmtDate(r.date)} · {r.location}</div>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <span style={{ fontSize: 13, padding: "4px 11px", borderRadius: 6, background: `${C.accent}12`, color: C.accent, display: "inline-block", fontFamily: MONO, fontWeight: 600 }}>{r.task}</span>
                  {r.description && <span style={{ fontSize: 13, color: C.muted, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", maxWidth: 420 }}>{r.description}</span>}
                </div>
              </div>
            )
          ))}
        </div>
      </div>
    </div>
  );
}

/*  EMPLOYEE DASHBOARD (UPDATED) 
   Changes:
   - LogTimeForm moved to top (highest priority, immediately after banner)
   - Removed 2-column grid that contained LogTimeForm + Recent Submissions
   - Recent Submissions now spans full width below stats
   - Edit functionality added inline in Recent Submissions
*/
function EmployeeDashboard({ user, reports, addReport, editReport }) {
  const myReports = useMemo(() => reports.filter(r => r.userId === user.id).sort((a, b) => b.date.localeCompare(a.date)), [reports, user.id]);
  const todayReports = myReports.filter(r => r.date === DEMO_TODAY);
  const totalMins = myReports.reduce((s, r) => s + r.minutes, 0);
  const daysActive = new Set(myReports.map(r => r.date)).size;

  /* Edit state */
  const [editingId, setEditingId] = useState(null);
  const [editForm, setEditForm] = useState({});

  const inpE = { width: "100%", padding: "7px 10px", borderRadius: 6, border: `1px solid ${C.border}`, background: "#F8F5F0", color: "#0A0A0A", fontSize: 11, outline: "none", boxSizing: "border-box" };

  const startEdit = (r) => {
    if (!isReportEditable(r.date)) return;
    setEditingId(r.id);
    setEditForm({ project: r.project || "", jiraNo: r.jiraNo || "", task: r.task || "", location: r.location || "", minutes: String(r.minutes || ""), description: r.description || "", date: r.date || DEMO_TODAY });
  };

  const saveEdit = (id) => {
    /* Block saving with an empty date — keeps the edit form open so the user can fix it */
    if (!editForm.date) return;
    if (editReport) editReport(id, { project: editForm.project, jiraNo: editForm.jiraNo, task: editForm.task, location: editForm.location, minutes: parseInt(editForm.minutes) || 0, description: editForm.description, date: editForm.date });
    setEditingId(null);
  };

  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 20 }}>
      {/* Banner */}
      <div style={{ background: "linear-gradient(135deg,rgba(16,185,129,.1),rgba(6,182,212,.06))", border: `1px solid ${C.border}`, borderRadius: 14, padding: "20px 26px", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 21, fontWeight: 700, color: "#0A0A0A" }}>Hey, {user.name.split(" ")[0]}! </div>
          <div style={{ fontSize: 13, color: C.muted, marginTop: 4 }}>
            {todayReports.length > 0 ? ` You've submitted ${todayReports.length} report${todayReports.length > 1 ? "s" : ""} today. Submit more anytime!` : " No report logged yet today  you can submit multiple entries!"}
          </div>
        </div>
        <div style={{ fontSize: 52 }}>✨</div>
      </div>

      {/* Stats */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 14 }}>
        <StatCard icon="📋" label="Total Reports" value={myReports.length}               sub="All submissions"   color={C.accent} />
        <StatCard icon="📅" label="Days Active"   value={daysActive}                     sub="Days with entries" color={C.green} />
        <StatCard icon="⏱️"  label="Hours Logged" value={fmtMins(totalMins)} sub="Total tracked"   color={C.cyan} />
      </div>

      {/* Recent Submissions  full width, with inline Edit */}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 16, overflow: "hidden" }}>
        <div style={{ padding: "14px 18px", borderBottom: `1px solid ${C.border}` }}>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A" }}>📋 Recent Submissions</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>Multiple entries per day are allowed  click  to edit any report</div>
        </div>
        <div style={{ padding: "12px 14px", display: "flex", flexDirection: "column", gap: 8, maxHeight: 480, overflowY: "auto" }}>
          {myReports.length === 0 && (
            <div style={{ textAlign: "center", padding: "32px", color: C.muted, fontSize: 12 }}>No reports yet. Log your first entry above!</div>
          )}
          {myReports.slice(0, 10).map(r => (
            editingId === r.id ? (
              /*  Inline edit card  */
              <div key={r.id} style={{ background: "#F5F1EC", border: `1px solid ${C.accent}40`, borderRadius: 9, padding: "12px 13px" }}>
                <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 9 }}>
                  <div style={{ fontSize: 11, fontWeight: 600, color: C.accent, fontFamily: MONO }}> Editing  {fmtDate(r.date)}</div>
                  <button onClick={() => setEditingId(null)} style={{ background: "transparent", border: "none", color: C.muted, fontSize: 14, cursor: "pointer", padding: 2 }}>×</button>
                </div>
                <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr 1fr", gap: 8 }}>
                    <div>
                      <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>PROJECT</div>
                      <input type="text" value={editForm.project} onChange={e => setEditForm(f => ({ ...f, project: e.target.value }))} style={inpE} />
                    </div>
                    <div>
                      <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>JIRA NO</div>
                      <input type="text" value={editForm.jiraNo || ""} onChange={e => setEditForm(f => ({ ...f, jiraNo: e.target.value }))} style={inpE} />
                    </div>
                    <div>
                      <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>LOCATION</div>
                      <select value={editForm.location} onChange={e => setEditForm(f => ({ ...f, location: e.target.value }))} style={inpE}>
                        {LOG_LOC_OPTS.map(l => <option key={l} value={l}>{FL[l] || ""} {l}</option>)}
                      </select>
                    </div>
                    <div>
                      <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>DATE</div>
                      <input type="date" value={editForm.date} onChange={e => setEditForm(f => ({ ...f, date: e.target.value }))} max={DEMO_TODAY} style={{ ...inpE, cursor: "pointer", fontFamily: MONO }} />
                    </div>
                  </div>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
                    <div>
                      <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>TASK</div>
                      <select value={editForm.task} onChange={e => setEditForm(f => ({ ...f, task: e.target.value }))} style={inpE}>
                        {TASK_OPTS.map(t => <option key={t} value={t}>{TICO[t] || ""} {t}</option>)}
                      </select>
                    </div>
                    <div>
                      <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>MINUTES</div>
                      <input type="number" value={editForm.minutes} onChange={e => setEditForm(f => ({ ...f, minutes: e.target.value }))} style={inpE} />
                    </div>
                  </div>
                  <div>
                    <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>DESCRIPTION</div>
                    <textarea rows={2} value={editForm.description} onChange={e => setEditForm(f => ({ ...f, description: e.target.value }))} style={{ ...inpE, resize: "vertical", lineHeight: 1.5 }} />
                  </div>
                  <div style={{ display: "flex", gap: 7, marginTop: 2 }}>
                    <button onClick={() => setEditingId(null)} style={{ flex: 1, padding: "7px", borderRadius: 6, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 11, fontWeight: 600, cursor: "pointer" }}>Cancel</button>
                    <button onClick={() => saveEdit(r.id)} style={{ flex: 2, padding: "7px", borderRadius: 6, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 11, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}> Save Changes</button>
                  </div>
                </div>
              </div>
            ) : (
              /*  Normal report card with Edit button  */
              <div key={r.id} style={{ background: "#F5F1EC", border: `1px solid ${C.border}`, borderRadius: 9, padding: "10px 13px" }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 4 }}>
                  <div style={{ fontSize: 11, fontWeight: 600, color: "#0A0A0A" }}>{r.project || r.task || "Work Entry"}</div>
                  <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                    <span style={{ fontSize: 11, color: C.cyan, fontFamily: MONO, fontWeight: 600 }}>{r.minutes}m</span>
                    {isReportEditable(r.date) ? (
                      <button
                        onClick={() => startEdit(r)}
                        style={{ padding: "2px 9px", borderRadius: 5, border: `1px solid ${C.border}`, background: "transparent", color: C.muted, fontSize: 10, cursor: "pointer", fontFamily: MONO, transition: "all .13s" }}
                        onMouseEnter={e => { e.currentTarget.style.borderColor = C.accent; e.currentTarget.style.color = C.accent; }}
                        onMouseLeave={e => { e.currentTarget.style.borderColor = C.border; e.currentTarget.style.color = C.muted; }}
                      > Edit</button>
                    ) : (
                      <span title="Reports older than 30 days cannot be edited" style={{ padding: "2px 9px", borderRadius: 5, border: `1px solid ${C.border}`, color: C.muted, fontSize: 10, fontFamily: MONO, opacity: .6 }}> Locked</span>
                    )}
                  </div>
                </div>
                <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 4 }}>{fmtDate(r.date)}  {r.location}</div>
                <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                  <span style={{ fontSize: 10, padding: "2px 7px", borderRadius: 5, background: `${C.accent}12`, color: C.accent, display: "inline-block", fontFamily: MONO }}>{r.task}</span>
                  {r.description && <span style={{ fontSize: 10, color: C.muted, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", maxWidth: 320 }}>{r.description}</span>}
                </div>
              </div>
            )
          ))}
        </div>
      </div>
    </div>
  );
}

/*  TEAM REPORTS PAGE (LEAD)  */
/*  REPORT EXPORT MODAL  */
/*  Reusable Excel export  builds the .xlsx from a list of reports and triggers
    the (Electron-safe) download. Used both by the configurable ReportExportModal
    (employee) and by the direct "Download Report" buttons on the Lead/Admin pages
    which export exactly what the Date & team filter currently shows. */
function exportReportsToExcel(reportList, users, fileName) {
  const allUsers = [...users];
  const totalMins = reportList.reduce((s, r) => s + (parseInt(r.minutes) || 0), 0);

  const rows = reportList.map(r => {
    const person = allUsers.find(u => u.id === r.userId);
    const hrs    = ((parseInt(r.minutes) || 0) / 60).toFixed(2);
    return {
      "Name":           person?.name     || "",
      "Email ID":       person?.email    || r.email || "",
      "Role":           r.userRole       || "",
      "Team":           person?.team     || "",
      "Date":           r.date           || "",
      "Location":       r.location       || "",
      "Project Name":   r.project        || "",
      "JIRA No":        r.jiraNo         || "",
      "Task Type":      r.task           || "",
      "Minutes Worked": r.minutes        || 0,
      "Hours Worked":   parseFloat(hrs)  || 0,
      "Description":    r.description    || "",
    };
  });
  rows.push({
    "Name": "", "Email ID": "", "Role": "", "Team": "",
    "Date": "", "Location": "", "Project Name": "", "JIRA No": "", "Task Type": "",
    "Minutes Worked": "", "Hours Worked": "", "Description": ""
  });
  rows.push({
    "Name": "TOTAL", "Email ID": `${reportList.length} records`,
    "Role": "", "Team": "",
    "Date": "", "Location": "", "Project Name": "", "JIRA No": "", "Task Type": "",
    "Minutes Worked": totalMins,
    "Hours Worked": parseFloat((totalMins / 60).toFixed(2)),
    "Description": ""
  });

  const ws = XLSX.utils.json_to_sheet(rows);
  ws["!cols"] = [
    { wch: 20 }, { wch: 28 }, { wch: 10 }, { wch: 14 }, { wch: 14 }, { wch: 12 },
    { wch: 26 }, { wch: 16 }, { wch: 18 }, { wch: 16 }, { wch: 14 }, { wch: 60 },
  ];
  ["A1","B1","C1","D1","E1","F1","G1","H1","I1","J1","K1","L1"].forEach(ref => {
    if (ws[ref]) ws[ref].s = { font: { bold: true }, fill: { fgColor: { rgb: "1E3A5F" } }, alignment: { horizontal: "center" } };
  });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Timezen Report");

  /* Base64 data URI keeps the download inside the renderer (Electron-safe). */
  const wbout   = XLSX.write(wb, { bookType: "xlsx", type: "base64" });
  const dataUri = `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${wbout}`;
  const a = document.createElement("a");
  a.href     = dataUri;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
}

function ReportExportModal({ role, user, reports, users, onClose }) {

  /*  Deduplicated user list (deduped by id from live DB users)  */
  const allUsers = useMemo(() => {
    const seen = new Set();
    return [...users].filter(u => {
      if (seen.has(u.id)) return false;
      seen.add(u.id);
      return true;
    });
  }, [users]);

  /*  Teams available per role  */
  const availableTeams = useMemo(() => {
    if (role === "admin") {
      const dynamicTeams = [...new Set(users.map(u => u.team).filter(Boolean))].sort();
      return ["All", ...dynamicTeams];
    }
    if (role === "lead") return [allUsers.find(u => u.id === (user.leadId || user.id))?.team || user.team || ""];
    return [];
  }, [role, user, users, allUsers]);

  const [selectedTeam, setSelectedTeam] = useState(role === "lead" ? availableTeams[0] : "All");

  /*  Multi-select member state: Set of ids, empty = all  */
  const [selectedIds, setSelectedIds] = useState(new Set());

  const [dateFilter, setDateFilter] = useState("today");
  const [customFrom, setCustomFrom] = useState("");
  const [customTo,   setCustomTo]   = useState("");

  /*  Unique members for the checklist (deduped, role-scoped)  */
  const availableMembers = useMemo(() => {
    if (role === "employee") return [];
    if (role === "lead") {
      const myLeadId = user.leadId || user.id;
      const leadUser = allUsers.find(u => u.id === myLeadId);
      const emps = allUsers.filter(u => u.role === "employee" && u.leadId === myLeadId);
      return leadUser ? [{ ...leadUser, pos: leadUser.pos || "Team Lead", _isLead: true }, ...emps] : emps;
    }
    /* admin  leads first (as section headers), then employees, both scoped by team */
    const leads = allUsers.filter(u => u.role === "lead").map(u => ({ ...u, pos: u.pos || "Team Lead", _isLead: true }));
    const emps  = allUsers.filter(u => u.role === "employee");
    let pool = [...leads, ...emps];
    if (selectedTeam !== "All") pool = pool.filter(u => u.team === selectedTeam);
    return pool;
  }, [role, user, selectedTeam, allUsers]);

  /* Reset selected members when team changes */
  useEffect(() => { setSelectedIds(new Set()); }, [selectedTeam]);

  /* Toggle a single member */
  const toggleMember = (id) => {
    setSelectedIds(prev => {
      const next = new Set(prev);
      next.has(id) ? next.delete(id) : next.add(id);
      return next;
    });
  };

  const selectAll   = () => setSelectedIds(new Set());
  const isAllSelected = selectedIds.size === 0;

  /*  Date range helper  */
  const getRange = () => {
    if (dateFilter === "today")  return { from: DEMO_TODAY, to: DEMO_TODAY, label: "Today" };
    if (dateFilter === "current_week") {
      const d = new Date(_today); const dow = d.getDay(); d.setDate(d.getDate() - (dow === 0 ? 6 : dow - 1));
      return { from: _fmt(d), to: DEMO_TODAY, label: "Current_Week" };
    }
    if (dateFilter === "past_week") {
      const d = new Date(_today); const dow = d.getDay(); const daysToMon = dow === 0 ? 6 : dow - 1;
      const pastSun = new Date(d); pastSun.setDate(d.getDate() - daysToMon - 1);
      const pastMon = new Date(pastSun); pastMon.setDate(pastSun.getDate() - 6);
      return { from: _fmt(pastMon), to: _fmt(pastSun), label: "Past_Week" };
    }
    if (dateFilter === "month")  { const d = new Date(_today); d.setDate(1); return { from: _fmt(d), to: DEMO_TODAY, label: "This_Month" }; }
    if (dateFilter === "custom") return { from: customFrom, to: customTo || customFrom, label: customFrom && customTo ? `${customFrom}_to_${customTo}` : customFrom ? `From_${customFrom}` : "Custom" };
    return { from: null, to: null, label: "All_Time" };
  };

  /*  Filtered report pool  */
  const filteredReports = useMemo(() => {
    let pool = [...reports];

    if (role === "employee") {
      pool = pool.filter(r => r.userId === user.id);
    } else if (role === "lead") {
      const myLeadId = user.leadId || user.id;
      pool = pool.filter(r => r.leadId === myLeadId || r.userId === myLeadId);
      if (selectedIds.size > 0) pool = pool.filter(r => selectedIds.has(r.userId));
    } else {
      /* admin */
      if (selectedTeam !== "All") {
        const teamMemberIds = new Set(allUsers.filter(u => u.team === selectedTeam).map(u => u.id));
        const teamLeadIds   = new Set(allUsers.filter(u => u.role === "lead" && u.team === selectedTeam).map(u => u.id));
        pool = pool.filter(r => teamMemberIds.has(r.userId) || teamLeadIds.has(r.leadId) || teamLeadIds.has(r.userId));
      }
      if (selectedIds.size > 0) pool = pool.filter(r => selectedIds.has(r.userId));
    }

    const { from, to } = getRange();
    if (from) pool = pool.filter(r => r.date >= from);
    if (to)   pool = pool.filter(r => r.date <= to);
    return pool;
  }, [reports, role, user, selectedTeam, selectedIds, dateFilter, customFrom, customTo, allUsers]);

  const totalMins   = filteredReports.reduce((s, r) => s + r.minutes, 0);
  const isCustomBad = dateFilter === "custom" && (!customFrom || !customTo);
  const canExport   = filteredReports.length > 0 && !isCustomBad;

  /*  Export  */
  const handleExport = () => {
    const { label } = getRange();
    const teamPart   = role === "employee" ? (user.team || "MyTeam").replace(/\s/g,"") :
                       selectedTeam === "All" ? "AllTeams" : selectedTeam.replace(/\s/g,"");
    const memberPart = role === "employee" ? user.name.replace(/\s/g,"_") :
                       selectedIds.size === 0 ? "AllMembers" :
                       selectedIds.size === 1
                         ? (allUsers.find(u => u.id === [...selectedIds][0])?.name || "Unknown").replace(/\s/g,"_")
                         : `${selectedIds.size}Members`;
    const fileName = `WorkPulse_${teamPart}_${memberPart}_${label}.xlsx`;
    exportReportsToExcel(filteredReports, allUsers, fileName);
    onClose();
  };

  /*  Styles  */
  const inpS = { padding: "8px 12px", borderRadius: 8, border: `1px solid ${C.border}`, background: "#F0EBE3", color: "#0A0A0A", fontSize: 12, outline: "none", fontFamily: MONO, width: "100%", boxSizing: "border-box" };
  const chip  = (active) => ({ padding: "7px 14px", borderRadius: 7, border: `1px solid ${active ? C.accent : C.border}`, background: active ? `${C.accent}18` : "transparent", color: active ? C.accent : C.dim, fontSize: 11, fontWeight: active ? 700 : 500, cursor: "pointer", fontFamily: MONO, transition: "all .15s" });

  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.82)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1100, padding: 20, animation: "wpFadeIn .2s ease", backdropFilter: "blur(2px)" }}
      onClick={e => { if (e.target === e.currentTarget) onClose(); }}>
      <div style={{ background: "#FFFFFF", border: `1px solid ${C.border}`, borderRadius: 18, width: "100%", maxWidth: 580, maxHeight: "90vh", overflow: "hidden", display: "flex", flexDirection: "column", boxShadow: "0 32px 100px rgba(0,0,0,.7)", animation: "wpPop .32s cubic-bezier(.34,1.56,.64,1)" }}>

        {/*  Header  */}
        <div style={{ padding: "18px 24px", borderBottom: `1px solid ${C.border}`, background: "linear-gradient(135deg,rgba(59,130,246,.12),rgba(99,102,241,.07))", display: "flex", alignItems: "center", justifyContent: "space-between", flexShrink: 0 }}>
          <div>
            <div style={{ fontFamily: SYNE, fontSize: 16, fontWeight: 800, color: "#0A0A0A" }}> Export Report</div>
            <div style={{ fontSize: 10, color: C.muted, marginTop: 3, fontFamily: MONO }}>Configure filters  Download as .xlsx Excel file</div>
          </div>
          <button onClick={onClose} style={{ background: "rgba(255,255,255,.06)", border: `1px solid ${C.border}`, color: C.dim, fontSize: 16, cursor: "pointer", borderRadius: 8, width: 32, height: 32, display: "flex", alignItems: "center", justifyContent: "center" }}>×</button>
        </div>

        {/*  Scrollable body  */}
        <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 20, overflowY: "auto" }}>

          {/*  Employee badge  */}
          {role === "employee" && (
            <div style={{ background: "rgba(59,130,246,.08)", border: `1px solid ${C.accent}30`, borderRadius: 10, padding: "10px 14px", display: "flex", alignItems: "center", gap: 10 }}>
              <div style={{ width: 34, height: 34, borderRadius: 9, background: GRAD_EMP, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 12, fontWeight: 700, color: "#fff" }}>{getInitials(user.name)}</div>
              <div>
                <div style={{ fontSize: 12, fontWeight: 700, color: "#0A0A0A", fontFamily: SYNE }}>{user.name}</div>
                <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{user.team}  Personal Reports Only</div>
              </div>
            </div>
          )}

          {/*  Team selector (admin only)  */}
          {role === "admin" && (
            <div>
              <div style={{ fontSize: 10, fontWeight: 700, color: C.dim, fontFamily: MONO, letterSpacing: ".07em", marginBottom: 7 }}>TEAM</div>
              <select value={selectedTeam} onChange={e => setSelectedTeam(e.target.value)} style={inpS}>
                <option value="All"> All Teams</option>
                {availableTeams.filter(t => t !== "All").map(t => <option key={t} value={t}>{t}</option>)}
              </select>
            </div>
          )}
          {role === "lead" && (
            <div>
              <div style={{ fontSize: 10, fontWeight: 700, color: C.dim, fontFamily: MONO, letterSpacing: ".07em", marginBottom: 7 }}>TEAM</div>
              <div style={{ ...inpS, background: "#F8F5F0", color: C.muted, cursor: "not-allowed", display: "flex", alignItems: "center", height: 38 }}>
                 {availableTeams[0]}
              </div>
            </div>
          )}

          {/*  Multi-select member checklist  */}
          {role !== "employee" && availableMembers.length > 0 && (
            <div>
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 8 }}>
                <div style={{ fontSize: 10, fontWeight: 700, color: C.dim, fontFamily: MONO, letterSpacing: ".07em" }}>
                  TEAM MEMBERS
                  <span style={{ marginLeft: 8, fontWeight: 400, color: C.muted }}>
                    {isAllSelected ? `All ${availableMembers.length} selected` : `${selectedIds.size} of ${availableMembers.length} selected`}
                  </span>
                </div>
                <button onClick={selectAll}
                  style={{ fontSize: 10, fontFamily: MONO, background: "transparent", border: "none", color: isAllSelected ? C.muted : C.accent, cursor: "pointer", textDecoration: "underline", padding: 0 }}>
                  {isAllSelected ? " All selected" : "Select All"}
                </button>
              </div>

              {/* Checklist box */}
              <div style={{ border: `1px solid ${C.border}`, borderRadius: 10, overflow: "hidden", maxHeight: 200, overflowY: "auto" }}>
                {availableMembers.map((m, i) => {
                  const checked = selectedIds.has(m.id);
                  return (
                    <div key={m.id}
                      onClick={() => toggleMember(m.id)}
                      style={{ display: "flex", alignItems: "center", gap: 12, padding: "9px 14px", cursor: "pointer", background: checked ? `${C.accent}10` : i % 2 === 0 ? "#F0EBE3" : "#F5F1EC", borderBottom: i < availableMembers.length - 1 ? `1px solid ${C.border}` : "none", transition: "background .12s" }}
                      onMouseEnter={e => { if (!checked) e.currentTarget.style.background = `${C.accent}08`; }}
                      onMouseLeave={e => { e.currentTarget.style.background = checked ? `${C.accent}10` : i % 2 === 0 ? "#F0EBE3" : "#F5F1EC"; }}>
                      {/* Custom checkbox */}
                      <div style={{ width: 17, height: 17, borderRadius: 5, border: `2px solid ${checked ? C.accent : C.border}`, background: checked ? C.accent : "transparent", flexShrink: 0, display: "flex", alignItems: "center", justifyContent: "center", transition: "all .12s" }}>
                        {checked && <span style={{ color: "#fff", fontSize: 10, fontWeight: 900, lineHeight: 1 }}></span>}
                      </div>
                      {/* Avatar */}
                      <div style={{ width: 28, height: 28, borderRadius: 8, background: checked ? GRAD_ACC : "#1A2740", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 10, fontWeight: 700, color: checked ? "#fff" : C.dim, flexShrink: 0, transition: "all .12s" }}>
                        {getInitials(m.name)}
                      </div>
                      <div style={{ flex: 1, minWidth: 0 }}>
                        <div style={{ fontSize: 12, fontWeight: checked ? 700 : 500, color: checked ? C.text : C.dim, fontFamily: SYNE, transition: "color .12s" }}>{m.name}</div>
                        <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{m.team}  {m.pos || m.role}</div>
                      </div>
                      {checked && <span style={{ fontSize: 9, padding: "2px 7px", borderRadius: 5, background: `${C.accent}20`, color: C.accent, fontFamily: MONO, border: `1px solid ${C.accent}30`, flexShrink: 0 }}>Selected</span>}
                    </div>
                  );
                })}
              </div>

              {/* Selected tags */}
              {selectedIds.size > 0 && (
                <div style={{ display: "flex", gap: 6, flexWrap: "wrap", marginTop: 8 }}>
                  {[...selectedIds].map(id => {
                    const m = availableMembers.find(u => u.id === id);
                    if (!m) return null;
                    return (
                      <span key={id} style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 10, padding: "3px 8px 3px 10px", borderRadius: 20, background: `${C.accent}15`, color: C.accent, fontFamily: MONO, border: `1px solid ${C.accent}30` }}>
                        {m.name}
                        <button onClick={e => { e.stopPropagation(); toggleMember(id); }}
                          style={{ background: "transparent", border: "none", color: C.accent, cursor: "pointer", fontSize: 11, lineHeight: 1, padding: 0, marginLeft: 2 }}>×</button>
                      </span>
                    );
                  })}
                  <button onClick={selectAll}
                    style={{ fontSize: 10, padding: "3px 8px", borderRadius: 20, background: "transparent", border: `1px solid ${C.border}`, color: C.muted, cursor: "pointer", fontFamily: MONO }}>
                    Clear all
                  </button>
                </div>
              )}
            </div>
          )}

          {/*  Date Filter Chips  */}
          <div>
            <div style={{ fontSize: 10, fontWeight: 700, color: C.dim, fontFamily: MONO, letterSpacing: ".07em", marginBottom: 8 }}>DATE RANGE</div>
            <div style={{ display: "flex", gap: 7, flexWrap: "wrap" }}>
              {[["today"," Today"],["current_week"," Current Week"],["past_week"," Past Week"],["month"," This Month"],["custom"," Custom"]].map(([v,lbl]) => (
                <button key={v} style={chip(dateFilter===v)} onClick={() => setDateFilter(v)}>{lbl}</button>
              ))}
            </div>
          </div>

          {/*  Custom date inputs  */}
          {dateFilter === "custom" && (
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14 }}>
              <div>
                <div style={{ fontSize: 10, fontWeight: 700, color: C.dim, fontFamily: MONO, letterSpacing: ".07em", marginBottom: 7 }}>FROM DATE</div>
                <input type="date" value={customFrom} max={DEMO_TODAY} onChange={e => setCustomFrom(e.target.value)}
                  style={{ ...inpS, borderColor: customFrom ? C.accent : C.border, color: customFrom ? C.accent : C.text }} />
              </div>
              <div>
                <div style={{ fontSize: 10, fontWeight: 700, color: C.dim, fontFamily: MONO, letterSpacing: ".07em", marginBottom: 7 }}>TO DATE</div>
                <input type="date" value={customTo} min={customFrom} max={DEMO_TODAY} onChange={e => setCustomTo(e.target.value)}
                  style={{ ...inpS, borderColor: customTo ? C.accent : C.border, color: customTo ? C.accent : C.text }} />
              </div>
            </div>
          )}

          {/*  Preview Stats  */}
          <div style={{ background: "#F0EBE3", border: `1px solid ${C.border}`, borderRadius: 12, padding: "14px 18px", display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 0 }}>
            {[
              { val: filteredReports.length, lbl: "RECORDS",    color: C.accent },
              { val: fmtMins(totalMins), lbl: "TOTAL HRS", color: C.cyan },
              { val: totalMins, lbl: "TOTAL MINS", color: C.green },
            ].map(({ val, lbl, color }, i) => (
              <div key={lbl} style={{ textAlign: "center", borderLeft: i > 0 ? `1px solid ${C.border}` : "none", padding: "0 8px" }}>
                <div style={{ fontSize: 22, fontWeight: 800, color, fontFamily: SYNE, lineHeight: 1.2 }}>{val}</div>
                <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginTop: 4, letterSpacing: ".06em" }}>{lbl}</div>
              </div>
            ))}
          </div>

          {/*  Excel columns  */}
          <div style={{ background: "rgba(59,130,246,.05)", border: `1px solid ${C.accent}20`, borderRadius: 10, padding: "10px 14px" }}>
            <div style={{ fontSize: 10, color: C.dim, fontFamily: MONO, letterSpacing: ".06em", marginBottom: 6 }}>EXCEL COLUMNS</div>
            <div style={{ display: "flex", gap: 7, flexWrap: "wrap" }}>
              {["Name","Email ID","Role","Team","Date","Location","Project Name","JIRA No","Task Type","Minutes Worked","Hours Worked","Description"].map(c => (
                <span key={c} style={{ fontSize: 10, padding: "3px 9px", borderRadius: 5, background: `${C.accent}15`, color: C.accent, fontFamily: MONO, border: `1px solid ${C.accent}25` }}>{c}</span>
              ))}
            </div>
          </div>

          {/*  Validations  */}
          {isCustomBad && (
            <div style={{ background: "rgba(245,158,11,.08)", border: `1px solid ${C.amber}30`, borderRadius: 9, padding: "9px 13px", fontSize: 11, color: C.amber, fontFamily: MONO }}>
               Please select both From and To dates for a custom range.
            </div>
          )}
          {filteredReports.length === 0 && !isCustomBad && (
            <div style={{ background: "rgba(239,68,68,.08)", border: `1px solid ${C.red}30`, borderRadius: 9, padding: "9px 13px", fontSize: 11, color: C.red, fontFamily: MONO }}>
               No records match the selected filters. Adjust your selection.
            </div>
          )}

          {/*  Actions  */}
          <div style={{ display: "flex", gap: 10 }}>
            <button onClick={onClose}
              style={{ flex: 1, padding: "12px", borderRadius: 9, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer", fontFamily: SYNE }}>
              Cancel
            </button>
            <button onClick={handleExport} disabled={!canExport}
              style={{ flex: 2, padding: "12px", borderRadius: 9, border: "none", background: canExport ? GRAD_ACC : C.border, color: "#fff", fontSize: 13, fontWeight: 700, cursor: canExport ? "pointer" : "not-allowed", fontFamily: SYNE, opacity: canExport ? 1 : .55, transition: "opacity .2s" }}>
              📤 Download Excel ({filteredReports.length} rows)
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

/*  REPORT DETAIL MODAL  */
function ReportDetailModal({ report, users, onClose }) {
  if (!report) return null;
  const person = users.find(u => u.id === report.userId)
    || (report.email ? users.find(u => (u.email || "").toLowerCase() === report.email.toLowerCase()) : null);
  const reporterName = person?.name || report.name || "Unknown";
  const reporterRole = report.userRole || person?.role || "";

  const ovl = { position: "fixed", inset: 0, background: "rgba(0,0,0,.72)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 20, animation: "wpFadeIn .2s ease", backdropFilter: "blur(2px)" };

  const Field = ({ label, value, wide }) => (
    <div style={{ gridColumn: wide ? "1 / -1" : undefined, background: "#F5F1EC", borderRadius: 9, padding: "11px 14px", border: `1px solid ${C.border}` }}>
      <div style={{ fontSize: 9, fontWeight: 700, color: C.muted, fontFamily: MONO, letterSpacing: ".07em", marginBottom: 4 }}>{label}</div>
      <div style={{ fontSize: 12, fontWeight: 600, color: value ? "#0A0A0A" : C.border2, whiteSpace: wide ? "pre-wrap" : "nowrap", wordBreak: "break-word", lineHeight: 1.6 }}>{value || "—"}</div>
    </div>
  );

  return (
    <div style={ovl} onClick={e => { if (e.target === e.currentTarget) onClose(); }}>
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 16, width: "100%", maxWidth: 520, overflow: "hidden", boxShadow: "0 24px 64px rgba(0,0,0,.55)", maxHeight: "90vh", display: "flex", flexDirection: "column", animation: "wpPop .32s cubic-bezier(.34,1.56,.64,1)" }}>

        {/* Header */}
        <div style={{ background: "linear-gradient(135deg,#3B82F6 0%,#6366F1 60%,#0EA5E9 100%)", padding: "18px 20px 16px", flexShrink: 0 }}>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between" }}>
            <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
              <div style={{ width: 42, height: 42, borderRadius: 11, background: "rgba(255,255,255,.2)", border: "2px solid rgba(255,255,255,.35)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 15, fontWeight: 800, color: "#fff" }}>
                {person?.avatar || getInitials(reporterName)}
              </div>
              <div>
                <div style={{ fontFamily: SYNE, fontSize: 15, fontWeight: 700, color: "#fff" }}>{reporterName}</div>
                <div style={{ fontSize: 10, color: "rgba(255,255,255,.75)", fontFamily: MONO, textTransform: "capitalize" }}>{reporterRole}</div>
              </div>
            </div>
            <button onClick={onClose} style={{ background: "rgba(0,0,0,.3)", border: "none", color: "#fff", borderRadius: 8, width: 30, height: 30, fontSize: 16, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}>×</button>
          </div>
          <div style={{ marginTop: 10, fontSize: 10, color: "rgba(255,255,255,.65)", fontFamily: MONO }}>
            Submitted {report.submittedAt ? new Date(report.submittedAt).toLocaleString("en-GB", { day: "2-digit", month: "short", year: "numeric", hour: "2-digit", minute: "2-digit" }) : fmtDate(report.date)}
          </div>
        </div>

        {/* Body */}
        <div style={{ padding: "20px", overflowY: "auto", flex: 1 }}>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
            <Field label="DATE"         value={fmtDate(report.date)} />
            <Field label="LOCATION"     value={`${FL[report.location] || ""} ${report.location || ""}`.trim()} />
            <Field label="TASK TYPE"    value={`${TICO[report.task] || ""} ${report.task || ""}`.trim()} />
            <Field label="MINUTES"      value={report.minutes ? `${report.minutes} min (${fmtMins(report.minutes)})` : null} />
            <Field label="PROJECT"      value={report.project} />
            <Field label="JIRA NO"      value={report.jiraNo} />
            <Field label="DESCRIPTION"  value={report.description} wide />
          </div>
        </div>

        {/* Footer */}
        <div style={{ padding: "12px 20px", borderTop: `1px solid ${C.border}`, display: "flex", justifyContent: "flex-end", flexShrink: 0 }}>
          <button onClick={onClose}
            style={{ padding: "8px 22px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer", fontFamily: MONO }}>
            Close
          </button>
        </div>
      </div>
    </div>
  );
}

/*  MULTI-SELECT DROPDOWN  */
function MultiSelectDropdown({ options, selected, onChange, placeholder, colorActive, minWidth }) {
  const [open, setOpen] = useState(false);
  const ref = useRef(null);

  useEffect(() => {
    const h = e => { if (ref.current && !ref.current.contains(e.target)) setOpen(false); };
    document.addEventListener("mousedown", h);
    return () => document.removeEventListener("mousedown", h);
  }, []);

  const isObj  = options.length > 0 && typeof options[0] === "object";
  const getVal = o => isObj ? o.value : o;
  const getLbl = o => isObj ? o.label  : o;

  const toggle = val => onChange(selected.includes(val) ? selected.filter(v => v !== val) : [...selected, val]);
  const col     = colorActive || C.accent;
  const isActive = selected.length > 0;

  const label = (() => {
    if (!isActive) return placeholder;
    if (selected.length === 1) {
      const match = options.find(o => getVal(o) === selected[0]);
      return match ? getLbl(match) : selected[0];
    }
    return `${selected.length} selected`;
  })();

  return (
    <div style={{ position: "relative" }} ref={ref}>
      <div onClick={() => setOpen(o => !o)}
        onMouseEnter={e => { if (!isActive) { e.currentTarget.style.borderColor = `${col}66`; e.currentTarget.style.background = "#FFFFFF"; } }}
        onMouseLeave={e => { if (!isActive) { e.currentTarget.style.borderColor = C.border; e.currentTarget.style.background = "#FAF7F4"; } }}
        style={{ padding: "6px 12px", borderRadius: 7, border: `1px solid ${isActive ? col : C.border}`, background: "#FAF7F4", color: isActive ? col : "#0A0A0A", fontSize: 11, fontFamily: MONO, cursor: "pointer", display: "flex", alignItems: "center", gap: 8, whiteSpace: "nowrap", minWidth: minWidth || 120, userSelect: "none", transition: "all .15s ease", boxShadow: isActive ? `0 2px 8px -3px ${col}66` : "none" }}>
        <span style={{ flex: 1, overflow: "hidden", textOverflow: "ellipsis", maxWidth: 160 }}>{label}</span>
        <span style={{ fontSize: 9, color: C.muted, flexShrink: 0, transition: "transform .2s ease", transform: open ? "rotate(180deg)" : "none", display: "inline-block" }}>▼</span>
      </div>
      {open && (
        <div style={{ position: "absolute", top: "calc(100% + 4px)", left: 0, zIndex: 200, background: C.card, border: `1px solid ${C.border}`, borderRadius: 10, boxShadow: "0 8px 24px rgba(0,0,0,.12)", minWidth: "100%", maxHeight: 220, overflowY: "auto", animation: "wpFadeInUp .18s ease", transformOrigin: "top" }}>
          {isActive && (
            <div onClick={() => onChange([])}
              onMouseEnter={e => { e.currentTarget.style.background = `${C.red}12`; }}
              onMouseLeave={e => { e.currentTarget.style.background = "transparent"; }}
              style={{ padding: "7px 14px", fontSize: 10, color: C.red, fontFamily: MONO, cursor: "pointer", borderBottom: `1px solid ${C.border}`, fontWeight: 700, transition: "background .15s ease" }}>
              ✕ Clear all
            </div>
          )}
          {options.map((opt, i) => {
            const val     = getVal(opt);
            const lbl     = getLbl(opt);
            const checked = selected.includes(val);
            return (
              <div key={val} onClick={() => toggle(val)}
                style={{ display: "flex", alignItems: "center", gap: 10, padding: "8px 14px", cursor: "pointer", background: checked ? `${col}10` : "transparent", borderBottom: i < options.length - 1 ? `1px solid ${C.border}` : "none" }}
                onMouseEnter={e => { if (!checked) e.currentTarget.style.background = "#F5F1EC"; }}
                onMouseLeave={e => { e.currentTarget.style.background = checked ? `${col}10` : "transparent"; }}>
                <div style={{ width: 14, height: 14, borderRadius: 3, border: `2px solid ${checked ? col : C.border2}`, background: checked ? col : "transparent", display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                  {checked && <span style={{ color: "#fff", fontSize: 9, lineHeight: 1, fontWeight: 700 }}>✓</span>}
                </div>
                <span style={{ fontSize: 11, color: checked ? col : "#0A0A0A", fontFamily: MONO, fontWeight: checked ? 600 : 400 }}>{lbl}</span>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

/*  TEAM REPORTS PAGE  */
function TeamReportsPage({ user, reports, users }) {
  const leadId = user.leadId || user.id;
  const myEmps = users.filter(u => u.role === "employee" && (u.leadId === leadId || u.leadId === user.id));
  const allTeamMembers = [user, ...myEmps];

  /*  Filter state  */
  const [filter, setFilter]         = useState("today");
  const [customFrom, setCustomFrom] = useState("");
  const [customTo, setCustomTo]     = useState("");
  const [userFilter, setUserFilter] = useState([]);
  const [locFilter,  setLocFilter]  = useState([]);
  const [taskFilter, setTaskFilter] = useState([]);
  const [projFilter, setProjFilter] = useState([]);
  const [q, setQ]                   = useState("");
  const [viewReport, setViewReport] = useState(null);
  const [showMissing, setShowMissing] = useState(false);
  const [showHoursBreakdown, setShowHoursBreakdown] = useState(false);

  /* Normalise for comparison */
  const norm = v => (v ? String(v).trim().toLowerCase() : "");

  /*  Report Status tracker  */
  const [trackerDate, setTrackerDate] = useState(DEMO_TODAY);
  const trackerReports     = useMemo(() => reports.filter(r => (r.leadId === leadId || r.userId === user.id) && r.date === trackerDate), [reports, leadId, user.id, trackerDate]);
  /* "Done" = logged a full 8h that day (matches the Missing Reports rule). */
  const trackerSubmittedIds = useMemo(() => fullDayUserIds(trackerReports), [trackerReports]);
  const trackerDateLabel   = trackerDate === DEMO_TODAY ? "Today" : trackerDate;

  /*  Unique projects for the project filter dropdown  */
  const projectOptions = useMemo(() => {
    const set = new Set(reports.filter(r => r.leadId === leadId || r.userId === user.id).map(r => (r.project || "").trim()).filter(Boolean));
    return [...set].sort();
  }, [reports, leadId, user.id]);

  /*  Data pipeline  */
  const poolAll    = useMemo(() => reports.filter(r => r.leadId === leadId || r.userId === user.id), [reports, leadId, user.id]);
  const poolByUser = useMemo(() => userFilter.length === 0 ? poolAll : poolAll.filter(r => userFilter.includes(r.userId)), [poolAll, userFilter]);
  const filteredByDate = useMemo(() => filterByDate(poolByUser, filter, customFrom, customTo), [poolByUser, filter, customFrom, customTo]);
  const filteredRows   = useMemo(() => filteredByDate.filter(r => {
    if (locFilter.length  > 0 && !locFilter.some(f  => norm(f) === norm(r.location))) return false;
    if (taskFilter.length > 0 && !taskFilter.some(f => norm(f) === norm(r.task)))     return false;
    if (projFilter.length > 0 && !projFilter.some(f => norm(f) === norm(r.project))) return false;
    if (!q) return true;
    const person = [...users].find(u => u.id === r.userId)
      || (r.email ? [...users].find(u => (u.email || "").toLowerCase() === r.email.toLowerCase()) : null);
    const hay = [
      person?.name  || "",
      r.project     || "",
      r.jiraNo      || "",
      r.task        || "",
      r.location    || "",
      r.description || "",
    ].join(" ").toLowerCase();
    return hay.includes(q.toLowerCase().trim());
  }), [filteredByDate, locFilter, taskFilter, projFilter, q, users]);

  /*  Stats based on filteredRows (respects ALL active filters)  */
  const totalMins       = filteredRows.reduce((s, r) => s + (parseInt(r.minutes) || 0), 0);
  const empReporterIds  = new Set(filteredRows.filter(r => myEmps.some(e => e.id === r.userId)).map(r => r.userId));
  const uniqueReporters = empReporterIds.size;   // employees only  leads excluded
  /* "Missing" = hasn't logged 8h (REQUIRED_DAILY_MINS) on every WEEKDAY in the
     selected period. An employee is flagged if ANY weekday in the range is short.
     Respects the MEMBER filter (poolByUser / scopedEmps) so it matches the other
     cards; still ignores location/task filters (being short on hours is about
     total time logged, not where/what the work was). */
  /* Inactive members are never "missing"  exclude them from the missing computation.
     Include the lead themselves (allTeamMembers = [lead, ...employees]) so the lead's
     own hours are counted when "all members" is selected, not just the team's. */
  const scopedEmps = useMemo(() => {
    const base = allTeamMembers.filter(e => e.status !== "inactive");
    return userFilter.length === 0 ? base : base.filter(e => userFilter.includes(e.id));
  }, [allTeamMembers, userFilter]);

  const periodWeekdays = useMemo(() => {
    let range = getPeriodRange(filter, customFrom, customTo);
    if (!range) {
      /* "All Time" / open-ended custom: start from the earliest report in scope. */
      const dates = poolByUser.map(r => r.date).filter(Boolean).sort();
      range = { from: dates[0] || DEMO_TODAY, to: DEMO_TODAY };
    }
    return weekdaysInRange(range);
  }, [filter, customFrom, customTo, poolByUser]);

  /* userId -> { date -> total minutes that day } within the period (member-scoped) */
  const minsByUserDay = useMemo(() => {
    const m = {};
    filterByDate(poolByUser, filter, customFrom, customTo).forEach(r => {
      if (!m[r.userId]) m[r.userId] = {};
      m[r.userId][r.date] = (m[r.userId][r.date] || 0) + (parseInt(r.minutes) || 0);
    });
    return m;
  }, [poolByUser, filter, customFrom, customTo]);

  const missingEmps = useMemo(() => scopedEmps
    .map(e => {
      const days = minsByUserDay[e.id] || {};
      const shortDays = periodWeekdays.filter(day => (days[day] || 0) < REQUIRED_DAILY_MINS);
      return { ...e, shortDays };
    })
    .filter(e => e.shortDays.length > 0), [scopedEmps, minsByUserDay, periodWeekdays]);
  const missingCount = missingEmps.length;
  const dateLabel       = filter === "today" ? "Today" : filter === "current_week" ? "Current Week" : filter === "past_week" ? "Past Week" : filter === "month" ? "This Month"
    : filter === "custom" && customFrom ? (customTo ? `${customFrom}  ${customTo}` : `From ${customFrom}`) : "All Time";

  /*  Team member breakdown (mirrors admin lead-breakdown)  */
  const memberBreakdown = myEmps.map(emp => {
    const empReports = filteredRows.filter(r => r.userId === emp.id);
    /* Store total minutes directly  not floored hours  so fmtMins shows
       correct hours AND remaining minutes (e.g. 90 min  "1h 30m", not "1h") */
    const mins       = empReports.reduce((s, r) => s + (parseInt(r.minutes) || 0), 0);
    const submitted  = empReports.length > 0;
    return { ...emp, count: empReports.length, mins, submitted };
  });

  const inpS = { padding: "6px 10px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 11, outline: "none", fontFamily: MONO };

  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 18 }}>
      {viewReport && <ReportDetailModal report={viewReport} users={users} onClose={() => setViewReport(null)} />}
      {showMissing && <MissingReportsModal missingEmps={missingEmps} reports={poolAll} users={users} dateLabel={getFilterDateStr(filter) || (filter === "today" ? DEMO_TODAY : dateLabel)} onClose={() => setShowMissing(false)} />}
      {showHoursBreakdown && <HoursBreakdownModal members={memberBreakdown} dateLabel={dateLabel} totalMins={totalMins} periodWeekdays={periodWeekdays} minsByUserDay={minsByUserDay} onClose={() => setShowHoursBreakdown(false)} />}

      {/*  Filter Bar  */}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: "14px 18px", display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 16, fontWeight: 700, color: "#0A0A0A", marginBottom: 3 }}>🔎 Date & Team Filter</div>
          <div style={{ fontSize: 13, color: C.muted, fontFamily: MONO }}>Filter your team's reports by date, member, location or task</div>
        </div>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap", alignItems: "center" }}>
          <DateFilter filter={filter} setFilter={setFilter} customFrom={customFrom} setCustomFrom={setCustomFrom} customTo={customTo} setCustomTo={setCustomTo} options={[["today","📅 Today"],["yesterday","📅 Yesterday"],["current_week","📆 Current Week"],["past_week","📅 Past Week"],["month","🗓️ Month"],["custom","✏️ Custom"]]} />
          <MultiSelectDropdown
            placeholder="All Members"
            options={[{ value: user.id, label: `${user.name} (Me)` }, ...myEmps.map(e => ({ value: e.id, label: e.name }))]}
            selected={userFilter}
            onChange={setUserFilter}
            minWidth={190}
          />
          <MultiSelectDropdown
            placeholder="All Locations"
            options={LOG_LOC_OPTS}
            selected={locFilter}
            onChange={setLocFilter}
            colorActive={C.cyan}
          />
          <MultiSelectDropdown
            placeholder="All Task Types"
            options={TASK_OPTS}
            selected={taskFilter}
            onChange={setTaskFilter}
            colorActive={C.purple}
          />
          <button onClick={() => {
              if (filteredRows.length === 0) return;
              const teamPart   = (user.team || "MyTeam").replace(/\s/g, "");
              const memberPart = userFilter.length === 0 ? "AllMembers"
                : userFilter.length === 1 ? (allTeamMembers.find(m => m.id === userFilter[0])?.name || "Member").replace(/\s/g, "_")
                : `${userFilter.length}Members`;
              const label = (dateLabel || "All_Time").replace(/\s+/g, "_");
              exportReportsToExcel(filteredRows, users, `WorkPulse_${teamPart}_${memberPart}_${label}.xlsx`);
            }}
            disabled={filteredRows.length === 0}
            title={filteredRows.length === 0 ? "No reports to export for the current filter" : "Download the current filtered view as Excel"}
            style={{ padding: "7px 11px", borderRadius: 8, border: `1px solid ${C.green}50`, background: `${C.green}12`, color: C.green, fontSize: 16, cursor: filteredRows.length === 0 ? "not-allowed" : "pointer", opacity: filteredRows.length === 0 ? .5 : 1, display: "flex", alignItems: "center" }}
            onMouseEnter={e => { if (filteredRows.length) e.currentTarget.style.background = `${C.green}22`; }}
            onMouseLeave={e => { e.currentTarget.style.background = `${C.green}12`; }}>
            ⬇️
          </button>
          {getFilterDateStr(filter) && (
            <span style={{ fontSize: 10, color: C.accent, background: `${C.accent}12`, border: `1px solid ${C.accent}30`, borderRadius: 7, padding: "5px 10px", fontFamily: MONO, fontWeight: 600, whiteSpace: "nowrap" }}>
              📅 {getFilterDateStr(filter)}
            </span>
          )}
        </div>
      </div>

      {/*  Stat Cards  */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 14 }}>
        <StatCard icon="📋" label="Total Reports"       value={filteredRows.length}              sub={dateLabel}                        color={C.accent} />
        <StatCard icon="✅" label="Active Reporters"    value={uniqueReporters}                  sub={`of ${myEmps.length} members`}    color={C.green}  />
        <div onClick={() => missingCount > 0 && setShowMissing(true)}
          style={{ cursor: missingCount > 0 ? "pointer" : "default" }}
          title={missingCount > 0 ? "Click to see who hasn't submitted" : undefined}>
          <StatCard icon="⚠️" label="Missing Reports"    value={missingCount}                     sub={filter === "today" ? "Under 8h logged today" : `Under 8h on a weekday  ${dateLabel}`} color={C.red}    />
        </div>
        <div onClick={() => totalMins > 0 && setShowHoursBreakdown(true)}
          style={{ cursor: totalMins > 0 ? "pointer" : "default" }}
          title={totalMins > 0 ? "Click to see breakdown by member" : undefined}>
          <StatCard icon="⏱️" label="Hours Logged" value={fmtMins(totalMins)} sub="Total by team · click to expand" color={C.cyan} />
        </div>
      </div>

      {/*  Report Status Tracker  */}
      <MissingTracker emps={myEmps} submitted={trackerSubmittedIds} dateLabel={trackerDateLabel} trackerDate={trackerDate} setTrackerDate={setTrackerDate} trackerReports={trackerReports} />

      {/*  Member-wise Breakdown  */}
      {memberBreakdown.length > 0 && (
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 12 }}>👥 Member-wise Breakdown  {dateLabel}</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 14 }}>
            {memberBreakdown.map((emp, i) => {
              const col = AVC[i % AVC.length][0];
              return (
                <div key={emp.id}
                  onMouseEnter={e => { e.currentTarget.style.transform = "translateY(-3px)"; e.currentTarget.style.boxShadow = `0 12px 26px -10px ${col}66`; e.currentTarget.style.borderColor = `${col}55`; }}
                  onMouseLeave={e => { e.currentTarget.style.transform = "none"; e.currentTarget.style.boxShadow = "none"; e.currentTarget.style.borderColor = C.border; }}
                  style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, overflow: "hidden", transition: "transform .25s cubic-bezier(.34,1.56,.64,1), box-shadow .25s ease, border-color .2s ease", cursor: "default" }}>
                  <div style={{ height: 3, background: col }} />
                  <div style={{ padding: "14px 16px" }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 9, marginBottom: 12 }}>
                      <div style={{ width: 36, height: 36, borderRadius: 10, background: `${col}20`, border: `1px solid ${col}40`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 13, fontWeight: 700, color: col }}>{emp.avatar || getInitials(emp.name)}</div>
                      <div>
                        <div style={{ fontSize: 13, fontWeight: 700, color: "#0A0A0A", fontFamily: SYNE }}>{emp.name}</div>
                        <div style={{ fontSize: 10, color: C.muted }}>{emp.pos || "Employee"}</div>
                      </div>
                    </div>
                    <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8, marginBottom: 10 }}>
                      {[["📋", emp.count, "reports"], ["⏱️", fmtMins(emp.mins), "logged"], [emp.submitted ? "✅" : "⚠️", emp.submitted ? "Done" : "Missing", "status"]].map(([ic, val, lbl]) => (
                        <div key={lbl} style={{ textAlign: "center", background: "#F5F1EC", borderRadius: 7, padding: "7px 4px" }}>
                          <div style={{ fontSize: 14, marginBottom: 2 }}>{ic}</div>
                          <div style={{ fontSize: 12, fontWeight: 700, color: "#0A0A0A", fontFamily: SYNE }}>{val}</div>
                          <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO }}>{lbl}</div>
                        </div>
                      ))}
                    </div>
                    <div style={{ height: 4, background: C.border, borderRadius: 2 }}>
                      <div style={{ height: "100%", width: emp.submitted ? "100%" : "0%", background: `linear-gradient(90deg,${col},${col}99)`, borderRadius: 2, transition: "width .5s" }} />
                    </div>
                    <div style={{ textAlign: "right", fontSize: 9, color: C.muted, fontFamily: MONO, marginTop: 3 }}>{emp.submitted ? "Submitted" : "Not submitted"}  {emp.count} entries</div>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/*  Search  */}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: "12px 18px" }}>
        <input type="text" placeholder=" Search by name, project, task..." value={q} onChange={e => setQ(e.target.value)}
          style={{ width: "100%", padding: "9px 13px", borderRadius: 8, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none", boxSizing: "border-box" }} />
      </div>

      <ReportsTable reports={filteredRows} users={users} title={` Team Reports  ${dateLabel}`} showReporter={true} onRowClick={setViewReport} />
    </div>
  );
}


/*  HOURS BREAKDOWN MODAL  */
function HoursBreakdownModal({ members, dateLabel, totalMins, periodWeekdays, minsByUserDay, onClose }) {
  const ovl = { position: "fixed", inset: 0, background: "rgba(0,0,0,.72)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: "48px 20px 24px", overflowY: "auto", animation: "wpFadeIn .2s ease", backdropFilter: "blur(2px)" };
  const fmtM = m => { const h = Math.floor(m / 60), mn = m % 60; return h > 0 ? `${h}h${mn > 0 ? ` ${mn}m` : ""}` : `${mn}m`; };
  const wdays = Array.isArray(periodWeekdays) ? periodWeekdays : [];
  const byDay  = minsByUserDay  || {};

  /* Enrich each member with compliance data */
  const enriched = useMemo(() => members.map(emp => {
    const dayMap    = byDay[emp.id] || {};
    const shortDays = wdays.filter(d => (dayMap[d] || 0) < REQUIRED_DAILY_MINS);
    const missingMins = shortDays.reduce((s, d) => s + Math.max(0, REQUIRED_DAILY_MINS - (dayMap[d] || 0)), 0);
    return { ...emp, shortDays, missingMins, compliant: shortDays.length === 0 };
  }).sort((a, b) => b.mins - a.mins), [members, byDay, wdays]);

  const [filter, setFilter] = useState("all"); // "all" | "short" | "ok"
  const visible = filter === "short" ? enriched.filter(e => !e.compliant) : filter === "ok" ? enriched.filter(e => e.compliant) : enriched;
  const maxMins = enriched[0]?.mins || 1;
  const shortCount = enriched.filter(e => !e.compliant).length;

  return (
    <div style={ovl} onClick={e => { if (e.target === e.currentTarget) onClose(); }}>
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 16, width: "100%", maxWidth: 580, overflow: "hidden", boxShadow: "0 24px 64px rgba(0,0,0,.55)", maxHeight: "80vh", display: "flex", flexDirection: "column", animation: "wpPop .32s cubic-bezier(.34,1.56,.64,1)" }}>

        {/* Header */}
        <div style={{ background: "linear-gradient(135deg,#0EA5E9 0%,#0284C7 60%,#0369A1 100%)", padding: "18px 20px 16px", flexShrink: 0 }}>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between" }}>
            <div>
              <div style={{ fontFamily: SYNE, fontSize: 16, fontWeight: 700, color: "#fff" }}>⏱️ Hours Logged by Member</div>
              <div style={{ fontSize: 10, color: "rgba(255,255,255,.75)", fontFamily: MONO, marginTop: 3 }}>Period: {dateLabel} · {wdays.length} working day{wdays.length !== 1 ? "s" : ""} · target 8h/day</div>
            </div>
            <button onClick={onClose} style={{ background: "rgba(0,0,0,.3)", border: "none", color: "#fff", borderRadius: 8, width: 30, height: 30, fontSize: 16, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}>×</button>
          </div>
          <div style={{ marginTop: 10, display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
            <div style={{ display: "inline-flex", alignItems: "center", gap: 6, background: "rgba(0,0,0,.2)", borderRadius: 7, padding: "5px 12px" }}>
              <span style={{ fontSize: 18, fontWeight: 800, color: "#fff", fontFamily: SYNE }}>{fmtM(totalMins)}</span>
              <span style={{ fontSize: 10, color: "rgba(255,255,255,.8)", fontFamily: MONO }}>total logged</span>
            </div>
            {shortCount > 0 && (
              <div style={{ display: "inline-flex", alignItems: "center", gap: 5, background: "rgba(239,68,68,.3)", borderRadius: 7, padding: "5px 12px" }}>
                <span style={{ fontSize: 14, fontWeight: 800, color: "#fff", fontFamily: SYNE }}>{shortCount}</span>
                <span style={{ fontSize: 10, color: "rgba(255,255,255,.85)", fontFamily: MONO }}>member{shortCount !== 1 ? "s" : ""} under 8h</span>
              </div>
            )}
            {shortCount === 0 && wdays.length > 0 && (
              <div style={{ display: "inline-flex", alignItems: "center", gap: 5, background: "rgba(16,185,129,.3)", borderRadius: 7, padding: "5px 12px" }}>
                <span style={{ fontSize: 12, fontWeight: 700, color: "#fff", fontFamily: MONO }}>✓ All members on track</span>
              </div>
            )}
          </div>
        </div>

        {/* Filter tabs */}
        <div style={{ display: "flex", gap: 0, borderBottom: `1px solid ${C.border}`, flexShrink: 0 }}>
          {[["all", `All (${enriched.length})`], ["short", `Under 8h (${shortCount})`], ["ok", `On track (${enriched.length - shortCount})`]].map(([k, lbl]) => (
            <button key={k} onClick={() => setFilter(k)}
              style={{ flex: 1, padding: "9px 8px", border: "none", borderBottom: filter === k ? `2px solid ${k === "short" ? C.red : k === "ok" ? C.green : C.accent}` : "2px solid transparent", background: "transparent", fontSize: 10, fontWeight: 700, color: filter === k ? (k === "short" ? C.red : k === "ok" ? C.green : C.accent) : C.muted, cursor: "pointer", fontFamily: MONO, transition: "color .15s, border-color .15s" }}>
              {lbl}
            </button>
          ))}
        </div>

        {/* Body */}
        <div style={{ overflowY: "auto", flex: 1, padding: "12px 16px", display: "flex", flexDirection: "column", gap: 8 }}>
          {visible.length === 0
            ? <div style={{ textAlign: "center", padding: "40px 20px", color: C.muted, fontSize: 12, fontFamily: MONO }}>
                {filter === "short" ? "✅ No members are under 8h for this period." : filter === "ok" ? "No fully-compliant members yet." : "No hours logged for this period."}
              </div>
            : visible.map((emp, i) => {
                const col      = AVC[enriched.indexOf(emp) % AVC.length][0];
                const barPct   = Math.round((emp.mins / maxMins) * 100);
                const totalPct = totalMins > 0 ? Math.round((emp.mins / totalMins) * 100) : 0;
                const required = wdays.length * REQUIRED_DAILY_MINS;
                const compPct  = required > 0 ? Math.min(100, Math.round((emp.mins / required) * 100)) : 100;
                const isShort  = !emp.compliant;
                return (
                  <div key={emp.id} style={{ background: "#F5F1EC", border: `1px solid ${isShort ? `${C.red}40` : C.border}`, borderRadius: 10, padding: "13px 14px", animation: "wpFadeIn .2s ease both" }}>
                    <div style={{ display: "flex", alignItems: "flex-start", gap: 12 }}>
                      <div style={{ width: 36, height: 36, borderRadius: 10, background: `${col}20`, border: `1px solid ${col}40`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 13, fontWeight: 700, color: col, flexShrink: 0, marginTop: 1 }}>
                        {emp.avatar || getInitials(emp.name)}
                      </div>
                      <div style={{ flex: 1, minWidth: 0 }}>
                        {/* Row 1: name + hours + badge */}
                        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 2 }}>
                          <div style={{ fontSize: 12, fontWeight: 700, color: "#0A0A0A", fontFamily: SYNE }}>{emp.name}</div>
                          <div style={{ display: "flex", alignItems: "center", gap: 7 }}>
                            {isShort
                              ? <span style={{ fontSize: 9, fontWeight: 700, color: C.red, background: `${C.red}14`, border: `1px solid ${C.red}30`, borderRadius: 5, padding: "2px 7px", fontFamily: MONO }}>
                                  {emp.shortDays.length} day{emp.shortDays.length !== 1 ? "s" : ""} short · −{fmtM(emp.missingMins)}
                                </span>
                              : <span style={{ fontSize: 9, fontWeight: 700, color: C.green, background: `${C.green}14`, border: `1px solid ${C.green}30`, borderRadius: 5, padding: "2px 7px", fontFamily: MONO }}>✓ On track</span>
                            }
                            <span style={{ fontSize: 12, fontWeight: 700, color: isShort ? C.red : C.green, fontFamily: MONO }}>{fmtM(emp.mins)}</span>
                          </div>
                        </div>
                        {/* Row 2: team + reports */}
                        <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 7 }}>
                          {emp.team || emp.pos || "Member"} · {emp.count} report{emp.count !== 1 ? "s" : ""} · {totalPct}% of team total
                        </div>
                        {/* Progress bar: vs required */}
                        <div style={{ position: "relative", height: 6, borderRadius: 3, background: isShort ? `${C.red}20` : `${C.green}20`, overflow: "hidden" }}>
                          <div style={{ position: "absolute", left: 0, top: 0, height: "100%", width: `${compPct}%`, background: isShort ? (compPct >= 75 ? C.amber : C.red) : C.green, borderRadius: 3, transition: "width .5s ease" }} />
                        </div>
                        <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginTop: 4, display: "flex", justifyContent: "space-between" }}>
                          <span>{compPct}% of required hours</span>
                          <span>{fmtM(emp.mins)} / {fmtM(required)}</span>
                        </div>
                      </div>
                    </div>
                  </div>
                );
              })
          }
        </div>

        {/* Footer */}
        <div style={{ padding: "12px 16px", borderTop: `1px solid ${C.border}`, flexShrink: 0, display: "flex", justifyContent: "flex-end" }}>
          <button onClick={onClose} style={{ padding: "8px 22px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer", fontFamily: MONO }}>Close</button>
        </div>
      </div>
    </div>
  );
}

/*  MISSING REPORTS MODAL (ADMIN)  */
function MissingReportsModal({ missingEmps, reports, users, dateLabel, onClose }) {
  const ovl = { position: "fixed", inset: 0, background: "rgba(0,0,0,.72)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: "48px 20px 24px", overflowY: "auto", animation: "wpFadeIn .2s ease", backdropFilter: "blur(2px)" };
  const isHoursMode = missingEmps.some(e => Array.isArray(e.shortDays));
  const [selectedEmp, setSelectedEmp] = useState(null);

  /* Format minutes → "2h 30m" or "45m" */
  const fmtMins = m => { const h = Math.floor(m / 60), mn = m % 60; return h > 0 ? `${h}h${mn > 0 ? ` ${mn}m` : ""}` : `${mn}m`; };

  /* Per-day detail for the selected employee */
  const dayDetails = useMemo(() => {
    if (!selectedEmp || !Array.isArray(selectedEmp.shortDays)) return [];
    const empReps = reports.filter(r => r.userId === selectedEmp.id);
    return selectedEmp.shortDays.map(day => {
      const logged  = empReps.filter(r => r.date === day).reduce((s, r) => s + (parseInt(r.minutes) || 0), 0);
      const missing = Math.max(0, 480 - logged);
      const pct     = Math.min(100, Math.round((logged / 480) * 100));
      return { date: day, logged, missing, pct };
    }).sort((a, b) => b.date.localeCompare(a.date));
  }, [selectedEmp, reports]);

  const empCol = selectedEmp ? AVC[missingEmps.findIndex(e => e.id === selectedEmp.id) % AVC.length]?.[0] || C.accent : null;

  return (
    <div style={ovl} onClick={e => { if (e.target === e.currentTarget) { selectedEmp ? setSelectedEmp(null) : onClose(); } }}>
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 16, width: "100%", maxWidth: 560, overflow: "hidden", boxShadow: "0 24px 64px rgba(0,0,0,.55)", maxHeight: "80vh", display: "flex", flexDirection: "column", animation: "wpPop .32s cubic-bezier(.34,1.56,.64,1)" }}>

        {/* Header */}
        <div style={{ background: "linear-gradient(135deg,#EF4444 0%,#DC2626 60%,#B91C1C 100%)", padding: "18px 20px 16px", flexShrink: 0 }}>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between" }}>
            <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
              {selectedEmp && (
                <button onClick={() => setSelectedEmp(null)}
                  style={{ background: "rgba(0,0,0,.25)", border: "none", color: "#fff", borderRadius: 7, padding: "4px 10px", fontSize: 11, cursor: "pointer", fontFamily: MONO, display: "flex", alignItems: "center", gap: 4 }}>
                  ← Back
                </button>
              )}
              <div>
                <div style={{ fontFamily: SYNE, fontSize: 16, fontWeight: 700, color: "#fff" }}>
                  {selectedEmp ? `📅 ${selectedEmp.name}` : "⚠️ Missing Reports"}
                </div>
                <div style={{ fontSize: 10, color: "rgba(255,255,255,.75)", fontFamily: MONO, marginTop: 3 }}>
                  {selectedEmp
                    ? `${dayDetails.length} short day${dayDetails.length !== 1 ? "s" : ""} · ${dateLabel}`
                    : `Period: ${dateLabel}`}
                </div>
              </div>
            </div>
            <button onClick={onClose} style={{ background: "rgba(0,0,0,.3)", border: "none", color: "#fff", borderRadius: 8, width: 30, height: 30, fontSize: 16, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}>×</button>
          </div>
          {!selectedEmp && (
            <div style={{ marginTop: 10, display: "inline-flex", alignItems: "center", gap: 6, background: "rgba(0,0,0,.2)", borderRadius: 7, padding: "5px 12px" }}>
              <span style={{ fontSize: 20, fontWeight: 800, color: "#fff", fontFamily: SYNE }}>{missingEmps.length}</span>
              <span style={{ fontSize: 10, color: "rgba(255,255,255,.8)", fontFamily: MONO }}>employee{missingEmps.length !== 1 ? "s" : ""} {isHoursMode ? "under 8h logged" : "without submission"}</span>
            </div>
          )}
        </div>

        {/* Body */}
        <div style={{ overflowY: "auto", flex: 1, padding: "14px 16px", display: "flex", flexDirection: "column", gap: 8 }}>

          {/* ── DETAIL VIEW ── */}
          {selectedEmp ? (
            dayDetails.length === 0
              ? <div style={{ textAlign: "center", padding: "40px 20px", color: C.muted, fontSize: 12, fontFamily: MONO }}>No short days found for this period.</div>
              : dayDetails.map(({ date, logged, missing, pct }) => (
                <div key={date} style={{ background: "#F5F1EC", border: `1px solid ${C.border}`, borderRadius: 10, padding: "13px 14px", animation: "wpFadeIn .2s ease both" }}>
                  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
                    <div style={{ fontSize: 12, fontWeight: 700, color: "#0A0A0A", fontFamily: SYNE }}>{fmtDate(date)}</div>
                    <div style={{ display: "flex", gap: 10, alignItems: "center" }}>
                      <span style={{ fontSize: 10, color: C.green, fontFamily: MONO, fontWeight: 600 }}>✓ {fmtMins(logged)}</span>
                      <span style={{ fontSize: 10, color: C.red,   fontFamily: MONO, fontWeight: 600 }}>✗ {fmtMins(missing)} short</span>
                    </div>
                  </div>
                  {/* Progress bar */}
                  <div style={{ height: 7, borderRadius: 4, background: `${C.red}22`, overflow: "hidden" }}>
                    <div style={{ height: "100%", width: `${pct}%`, borderRadius: 4, background: pct >= 80 ? C.green : pct >= 50 ? C.amber : C.red, transition: "width .5s ease" }} />
                  </div>
                  <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginTop: 5, display: "flex", justifyContent: "space-between" }}>
                    <span>{pct}% of 8h target</span>
                    <span>{fmtMins(logged)} / 8h 0m</span>
                  </div>
                </div>
              ))

          ) : (
          /* ── LIST VIEW ── */
            missingEmps.length === 0
              ? <div style={{ textAlign: "center", padding: "40px 20px", color: C.muted, fontSize: 12, fontFamily: MONO }}>
                  {isHoursMode ? "✅ Everyone logged 8h on every weekday this period." : "✅ All employees have submitted for this period."}
                </div>
              : missingEmps.map((emp, i) => {
                  const lead      = users.find(u => u.id === emp.leadId);
                  const lastRep   = reports.filter(r => r.userId === emp.id).sort((a, b) => b.date.localeCompare(a.date))[0];
                  const lastDate  = lastRep ? fmtDate(lastRep.date) : null;
                  const col       = AVC[i % AVC.length][0];
                  const shortDays = Array.isArray(emp.shortDays) ? emp.shortDays : null;
                  const clickable = !!shortDays;
                  return (
                    <div key={emp.id}
                      onClick={() => { if (clickable) setSelectedEmp(emp); }}
                      onMouseEnter={e => { if (clickable) { e.currentTarget.style.background = "rgba(59,130,246,.07)"; e.currentTarget.style.borderColor = `${C.accent}40`; } }}
                      onMouseLeave={e => { e.currentTarget.style.background = "#F5F1EC"; e.currentTarget.style.borderColor = C.border; }}
                      style={{ background: "#F5F1EC", border: `1px solid ${C.border}`, borderRadius: 10, padding: "12px 14px", display: "flex", alignItems: "center", gap: 12, cursor: clickable ? "pointer" : "default", transition: "background .15s, border-color .15s" }}>
                      <div style={{ width: 38, height: 38, borderRadius: 10, background: `${col}20`, border: `1px solid ${col}40`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 13, fontWeight: 700, color: col, flexShrink: 0 }}>
                        {emp.avatar || getInitials(emp.name)}
                      </div>
                      <div style={{ flex: 1, minWidth: 0 }}>
                        <div style={{ fontSize: 12, fontWeight: 700, color: "#0A0A0A", fontFamily: SYNE }}>{emp.name}</div>
                        <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginTop: 2 }}>
                          {emp.team || "—"}{lead ? ` · Lead: ${lead.name}` : ""}
                        </div>
                      </div>
                      <div style={{ textAlign: "right", flexShrink: 0, display: "flex", alignItems: "center", gap: 8 }}>
                        <div>
                          <div style={{ fontSize: 9, fontWeight: 700, color: C.red, fontFamily: MONO, letterSpacing: ".06em" }}>{isHoursMode ? "UNDER 8H" : "NOT SUBMITTED"}</div>
                          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginTop: 2 }}>
                            {shortDays ? `${shortDays.length} day${shortDays.length !== 1 ? "s" : ""} short` : (lastDate ? `Last: ${lastDate}` : "Never submitted")}
                          </div>
                        </div>
                        {clickable && <span style={{ fontSize: 16, color: C.muted, lineHeight: 1 }}>›</span>}
                      </div>
                    </div>
                  );
                })
          )}
        </div>

        {/* Footer */}
        <div style={{ padding: "12px 16px", borderTop: `1px solid ${C.border}`, flexShrink: 0, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          {selectedEmp
            ? <button onClick={() => setSelectedEmp(null)} style={{ padding: "8px 18px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer", fontFamily: MONO }}>← Back to list</button>
            : <span />}
          <button onClick={onClose} style={{ padding: "8px 22px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer", fontFamily: MONO }}>Close</button>
        </div>
      </div>
    </div>
  );
}

/*  ORG REPORTS PAGE (ADMIN)  */
function OrgReportsPage({ reports, users, csvRows = 0, onDownloadCSV, onClearCSV }) {
  const [filter, setFilter] = useState("today");
  const [customFrom, setCustomFrom] = useState("");
  const [customTo, setCustomTo] = useState("");
  const [leadFilter, setLeadFilter] = useState([]);
  const [userFilter, setUserFilter] = useState([]);
  const [locFilter,  setLocFilter]   = useState([]);
  const [taskFilter, setTaskFilter]  = useState([]);
  const [q, setQ] = useState("");
  const [viewReport, setViewReport] = useState(null);
  const [showMissing, setShowMissing] = useState(false);
  const [showHoursBreakdown, setShowHoursBreakdown] = useState(false);
  const [leadTrackerDate, setLeadTrackerDate] = useState(DEMO_TODAY);

  /* Normalise a field value for comparison: trim + lowercase */
  const norm = v => (v ? String(v).trim().toLowerCase() : "");

  /* Build the pool scoped by lead/team */
  const poolByLead = useMemo(() => leadFilter.length === 0 ? reports : reports.filter(r => leadFilter.includes(r.leadId)), [reports, leadFilter]);
  /* Scope by selected user */
  const poolByUser = useMemo(() => userFilter.length === 0 ? poolByLead : poolByLead.filter(r => userFilter.includes(r.userId)), [poolByLead, userFilter]);
  /* Date filter */
  const filteredByDate = useMemo(() => filterByDate(poolByUser, filter, customFrom, customTo), [poolByUser, filter, customFrom, customTo]);


  /* Apply remaining filters + search  AND logic */
  const filteredRows = useMemo(() => filteredByDate.filter(r => {
    if (locFilter.length  > 0 && !locFilter.some(f  => norm(f) === norm(r.location))) return false;
    if (taskFilter.length > 0 && !taskFilter.some(f => norm(f) === norm(r.task)))     return false;
    if (!q) return true;
    const person = [...users].find(u => u.id === r.userId)
      || (r.email ? [...users].find(u => (u.email || "").toLowerCase() === r.email.toLowerCase()) : null);
    const hay = [
      person?.name  || "",
      r.project     || "",
      r.task        || "",
      r.location    || "",
      r.description || "",
    ].join(" ").toLowerCase();
    return hay.includes(q.toLowerCase().trim());
  }), [filteredByDate, locFilter, taskFilter, q, users]);

  /* Stats based on filteredRows (respects ALL active filters) */
  const totalMins = filteredRows.reduce((s, r) => s + (parseInt(r.minutes) || 0), 0);
  /* Scope allEmps to the current lead/team filter so the denominator matches */
  const allEmps = leadFilter.length === 0
    ? users.filter(u => u.role === "employee")
    : users.filter(u => u.role === "employee" && leadFilter.includes(u.leadId));
  /* Count only employees in filteredRows  leads are excluded from this stat */
  const empReporterIds  = new Set(filteredRows.filter(r => allEmps.some(e => e.id === r.userId)).map(r => r.userId));
  const uniqueReporters = empReporterIds.size;
  /* "Missing" uses the 8-hour-per-weekday rule (same as the Lead portal):
     an employee is flagged if ANY weekday in the selected period has under
     480 min logged. Based on the date-scoped pool only (filteredByDate)  NOT
     filteredRows, so location/task/search filters don't make a real submission
     look "missing". Inactive employees are never counted. */
  const adminPeriodWeekdays = (() => {
    let range = getPeriodRange(filter, customFrom, customTo);
    if (!range) {
      /* "All Time" / open-ended custom: start from the earliest report in scope. */
      const dates = poolByUser.map(r => r.date).filter(Boolean).sort();
      range = { from: dates[0] || DEMO_TODAY, to: DEMO_TODAY };
    }
    return weekdaysInRange(range);
  })();
  /* userId -> { date -> total minutes that day } within the period */
  const adminMinsByUserDay = (() => {
    const m = {};
    filteredByDate.forEach(r => {
      if (!m[r.userId]) m[r.userId] = {};
      m[r.userId][r.date] = (m[r.userId][r.date] || 0) + (parseInt(r.minutes) || 0);
    });
    return m;
  })();
  /* Missing pool = BOTH leads and employees, scoped to the current lead/team and
     member filters. A lead is matched by their own id; an employee by their leadId. */
  const missingPool = (() => {
    let pool = leadFilter.length === 0
      ? users.filter(u => u.role === "employee" || u.role === "lead")
      : users.filter(u =>
          (u.role === "employee" && leadFilter.includes(u.leadId)) ||
          (u.role === "lead"     && leadFilter.includes(u.id)));
    if (userFilter.length > 0) pool = pool.filter(u => userFilter.includes(u.id));
    return pool;
  })();
  const missingEmps = missingPool
    .filter(e => e.status !== "inactive")
    .map(e => {
      const days = adminMinsByUserDay[e.id] || {};
      const shortDays = adminPeriodWeekdays.filter(day => (days[day] || 0) < REQUIRED_DAILY_MINS);
      return { ...e, shortDays };
    })
    .filter(e => e.shortDays.length > 0);
  const missingCount    = missingEmps.length;

  /*  Leads report tracker (separate date, independent of filters)  */
  const allLeads         = users.filter(u => u.role === "lead");
  const leadTrackerReps  = reports.filter(r => r.date === leadTrackerDate && allLeads.some(l => l.id === r.userId));
  const leadSubmittedIds = fullDayUserIds(leadTrackerReps); // "done" = logged a full 8h that day
  const leadTrackerLabel = leadTrackerDate === DEMO_TODAY ? "Today" : leadTrackerDate;

  const dateLabel       = filter === "today" ? "Today" : filter === "current_week" ? "Current Week" : filter === "past_week" ? "Past Week" : filter === "month" ? "This Month" : filter === "custom" && customFrom ? (customTo ? `${customFrom}  ${customTo}` : `From ${customFrom}`) : "All Time";

  /* Users available for the user filter (scoped by lead selection) */
  const availableUsers = useMemo(() => {
    const all = [...users.filter(u => u.role === "lead"), ...users.filter(u => u.role === "employee")];
    return leadFilter.length === 0 ? all : all.filter(u => leadFilter.includes(u.leadId) || leadFilter.includes(u.id));
  }, [users, leadFilter]);

  /* When the team filter changes, drop any selected users that are no longer in scope */
  useEffect(() => {
    setUserFilter(prev => {
      if (prev.length === 0) return prev;
      const validIds = new Set(availableUsers.map(u => u.id));
      const next = prev.filter(id => validIds.has(id));
      return next.length === prev.length ? prev : next;
    });
  }, [availableUsers]);

  /* Per-user breakdown for the Hours Breakdown modal */
  const adminMemberBreakdown = useMemo(() => availableUsers.map(u => {
    const empReps = filteredRows.filter(r => r.userId === u.id);
    const mins    = empReps.reduce((s, r) => s + (parseInt(r.minutes) || 0), 0);
    return { ...u, count: empReps.length, mins };
  }).filter(u => u.mins > 0), [availableUsers, filteredRows]);

  const leadBreakdown = users.filter(u => u.role === "lead").map((l, idx) => {
    const color    = l.color || AVC[idx % AVC.length][0];
    const lr       = filteredRows.filter(r => r.leadId === l.id);
    const teamEmps = users.filter(u => u.role === "employee" && u.leadId === l.id);
    const submitters = new Set(lr.map(r => r.userId));
    const missing  = teamEmps.filter(e => !submitters.has(e.id)).length;
    /* Store total minutes (not floored hours) so fmtMins shows correct h+m */
    const totalMins = lr.reduce((s, r) => s + (parseInt(r.minutes) || 0), 0);
    return { ...l, color, count: lr.length, empCount: teamEmps.length, missing, totalMins };
  });

  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 18 }}>
      {viewReport  && <ReportDetailModal  report={viewReport}  users={users} onClose={() => setViewReport(null)} />}
      {showMissing && <MissingReportsModal missingEmps={missingEmps} reports={reports} users={users} dateLabel={dateLabel} onClose={() => setShowMissing(false)} />}
      {showHoursBreakdown && <HoursBreakdownModal members={adminMemberBreakdown} dateLabel={dateLabel} totalMins={totalMins} periodWeekdays={adminPeriodWeekdays} minsByUserDay={adminMinsByUserDay} onClose={() => setShowHoursBreakdown(false)} />}

      {/*  CSV Time-Log Export Panel  */}
      <div style={{ background: "linear-gradient(135deg,rgba(16,185,129,.07),rgba(6,182,212,.05))", border: `1px solid ${C.green}30`, borderRadius: 12, padding: "14px 20px", display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
          <div style={{ width: 40, height: 40, borderRadius: 10, background: `${C.green}18`, border: `1px solid ${C.green}30`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18 }}>🗄️</div>
          <div>
            <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A" }}>🗄️ Database Time-Log</div>
            <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>
              Auto-saved on every Log Time submission (employees &amp; leads) &nbsp;&nbsp;
              <span style={{ color: C.green, fontWeight: 700 }}>{csvRows} row{csvRows !== 1 ? "s" : ""}</span> recorded
            </div>
            <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginTop: 2 }}>
              Columns: Email ID  Date  Location  Hours Worked  Project Name  Task Type  Destination  Submitted At
            </div>
          </div>
        </div>
        <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
          <button
            onClick={onDownloadCSV}
            style={{ padding: "8px 16px", borderRadius: 8, border: `1px solid ${C.green}50`, background: `${C.green}15`, color: C.green, fontSize: 11, fontWeight: 700, cursor: "pointer", fontFamily: MONO, display: "flex", alignItems: "center", gap: 6, whiteSpace: "nowrap", transition: "background .15s" }}
            onMouseEnter={e => e.currentTarget.style.background = `${C.green}28`}
            onMouseLeave={e => e.currentTarget.style.background = `${C.green}15`}>
            ⬇️ Download CSV
          </button>

        </div>
      </div>

      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: "14px 18px", display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 16, fontWeight: 700, color: "#0A0A0A", marginBottom: 3 }}>🔎 Date & Team Filter</div>
          <div style={{ fontSize: 13, color: C.muted, fontFamily: MONO }}>Filter company-wide reports by date or team</div>
        </div>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap", alignItems: "center" }}>
          <DateFilter filter={filter} setFilter={setFilter} customFrom={customFrom} setCustomFrom={setCustomFrom} customTo={customTo} setCustomTo={setCustomTo} />
          <MultiSelectDropdown
            placeholder="All Teams"
            options={users.filter(u => u.role === "lead").map(l => ({ value: l.id, label: `${l.name} (${l.team})` }))}
            selected={leadFilter}
            onChange={setLeadFilter}
            minWidth={190}
          />
          <MultiSelectDropdown
            placeholder="All Users"
            options={availableUsers.map(u => ({ value: u.id, label: `${u.name} (${u.role})` }))}
            selected={userFilter}
            onChange={setUserFilter}
            minWidth={190}
          />
          <MultiSelectDropdown
            placeholder="All Locations"
            options={LOG_LOC_OPTS}
            selected={locFilter}
            onChange={setLocFilter}
            colorActive={C.cyan}
          />
          <MultiSelectDropdown
            placeholder="All Task Types"
            options={TASK_OPTS}
            selected={taskFilter}
            onChange={setTaskFilter}
            colorActive={C.purple}
          />
          <button onClick={() => {
              if (filteredRows.length === 0) return;
              const teamPart   = leadFilter.length === 0 ? "AllTeams"
                : leadFilter.length === 1 ? (users.find(u => u.id === leadFilter[0])?.team || "Team").replace(/\s/g, "")
                : `${leadFilter.length}Teams`;
              const memberPart = userFilter.length === 0 ? "AllMembers"
                : userFilter.length === 1 ? (users.find(u => u.id === userFilter[0])?.name || "Member").replace(/\s/g, "_")
                : `${userFilter.length}Members`;
              const label = (dateLabel || "All_Time").replace(/\s+/g, "_");
              exportReportsToExcel(filteredRows, users, `WorkPulse_${teamPart}_${memberPart}_${label}.xlsx`);
            }}
            disabled={filteredRows.length === 0}
            title={filteredRows.length === 0 ? "No reports to export for the current filter" : "Download the current filtered view as Excel"}
            style={{ padding: "7px 11px", borderRadius: 8, border: `1px solid ${C.green}50`, background: `${C.green}12`, color: C.green, fontSize: 16, cursor: filteredRows.length === 0 ? "not-allowed" : "pointer", opacity: filteredRows.length === 0 ? .5 : 1, display: "flex", alignItems: "center" }}
            onMouseEnter={e => { if (filteredRows.length) e.currentTarget.style.background = `${C.green}22`; }}
            onMouseLeave={e => { e.currentTarget.style.background = `${C.green}12`; }}>
            ⬇️
          </button>
          {getFilterDateStr(filter) && (
            <span style={{ fontSize: 10, color: C.accent, background: `${C.accent}12`, border: `1px solid ${C.accent}30`, borderRadius: 7, padding: "5px 10px", fontFamily: MONO, fontWeight: 600, whiteSpace: "nowrap" }}>
              📅 {getFilterDateStr(filter)}
            </span>
          )}
        </div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 14 }}>
        <StatCard icon="📋" label="Total Reports"    value={filteredRows.length}             sub={dateLabel}                        color={C.accent} />
        <StatCard icon="✅" label="Active Reporters" value={uniqueReporters}                 sub={`of ${allEmps.length} employees`} color={C.green} />
        <div onClick={() => missingCount > 0 && setShowMissing(true)}
          style={{ cursor: missingCount > 0 ? "pointer" : "default" }}
          title={missingCount > 0 ? "Click to see who is under 8h" : undefined}>
          <StatCard icon="⚠️" label="Missing Reports" value={missingCount} sub={filter === "today" ? "Under 8h logged today" : `Under 8h on a weekday  ${dateLabel}`} color={C.red} />
        </div>
        <div onClick={() => totalMins > 0 && setShowHoursBreakdown(true)}
          style={{ cursor: totalMins > 0 ? "pointer" : "default" }}
          title={totalMins > 0 ? "Click to see breakdown by member" : undefined}>
          <StatCard icon="⏱️" label="Total Hours" value={fmtMins(totalMins)} sub="Org-wide · click to expand" color={C.cyan} />
        </div>
      </div>

      <div>
        <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 12 }}>👥 Team-wise Breakdown  {dateLabel}</div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 14 }}>
          {leadBreakdown.map(l => (
            <div key={l.id}
              onMouseEnter={e => { e.currentTarget.style.transform = "translateY(-3px)"; e.currentTarget.style.boxShadow = `0 12px 26px -10px ${l.color}66`; e.currentTarget.style.borderColor = `${l.color}55`; }}
              onMouseLeave={e => { e.currentTarget.style.transform = "none"; e.currentTarget.style.boxShadow = "none"; e.currentTarget.style.borderColor = C.border; }}
              style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, overflow: "hidden", transition: "transform .25s cubic-bezier(.34,1.56,.64,1), box-shadow .25s ease, border-color .2s ease", cursor: "default" }}>
              <div style={{ height: 3, background: l.color }} />
              <div style={{ padding: "14px 16px" }}>
                <div style={{ display: "flex", alignItems: "center", gap: 9, marginBottom: 12 }}>
                  <div style={{ width: 36, height: 36, borderRadius: 10, background: `${l.color}20`, border: `1px solid ${l.color}40`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 12, fontWeight: 700, color: l.color }}>{l.avatar}</div>
                  <div>
                    <div style={{ fontSize: 13, fontWeight: 700, color: "#0A0A0A", fontFamily: SYNE }}>{l.team}</div>
                    <div style={{ fontSize: 10, color: C.muted }}>Lead: {l.name}</div>
                  </div>
                </div>
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8, marginBottom: 10 }}>
                  {[["📋", l.count, "reports"], ["⏱️", fmtMins(l.totalMins), "logged"], ["⚠️", l.missing, "missing"]].map(([ic, val, lbl]) => (
                    <div key={lbl} style={{ textAlign: "center", background: "#F5F1EC", borderRadius: 7, padding: "7px 4px" }}>
                      <div style={{ fontSize: 14, marginBottom: 2 }}>{ic}</div>
                      <div style={{ fontSize: 13, fontWeight: 700, color: "#0A0A0A", fontFamily: SYNE }}>{val}</div>
                      <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO }}>{lbl}</div>
                    </div>
                  ))}
                </div>
                <div style={{ height: 4, background: C.border, borderRadius: 2 }}>
                  <div style={{ height: "100%", width: `${l.empCount ? Math.round(((l.empCount - l.missing) / l.empCount) * 100) : 0}%`, background: `linear-gradient(90deg,${l.color},${l.color}99)`, borderRadius: 2, transition: "width .5s" }} />
                </div>
                <div style={{ textAlign: "right", fontSize: 9, color: C.muted, fontFamily: MONO, marginTop: 3 }}>{l.empCount - l.missing}/{l.empCount} submitted</div>
              </div>
            </div>
          ))}
        </div>
      </div>

      {/*  Leads Report Status tracker  */}
      <div>
        <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 12 }}> Leads Report Status</div>
        <MissingTracker
          emps={allLeads.map(l => ({ ...l, pos: l.pos || "Team Lead" }))}
          submitted={leadSubmittedIds}
          dateLabel={leadTrackerLabel}
          trackerDate={leadTrackerDate}
          setTrackerDate={setLeadTrackerDate}
          trackerReports={leadTrackerReps}
        />
      </div>

      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: "12px 18px" }}>
        <input type="text" placeholder=" Search by name, project, task..." value={q} onChange={e => setQ(e.target.value)}
          style={{ width: "100%", padding: "9px 13px", borderRadius: 8, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none", boxSizing: "border-box" }} />
      </div>
      <ReportsTable reports={filteredRows} users={users} title={` All Reports  ${dateLabel}`} showReporter={true} onRowClick={setViewReport} />
    </div>
  );
}

/*  MY REPORTS PAGE  */
function MyReportsPage({ user, reports, users = [], editReport }) {
  const [filter, setFilter] = useState("all");
  const [customFrom, setCustomFrom] = useState("");
  const [customTo, setCustomTo] = useState("");
  const [showExport, setShowExport] = useState(false);
  const myReports = useMemo(() => filterByDate(reports.filter(r => r.userId === user.id), filter, customFrom, customTo).sort((a, b) => b.date.localeCompare(a.date)), [reports, user.id, filter, customFrom, customTo]);
  const totalMins = myReports.reduce((s, r) => s + r.minutes, 0);
  const daysWithReports = new Set(myReports.map(r => r.date)).size;
  const byDate = useMemo(() => {
    const m = {};
    myReports.forEach(r => { if (!m[r.date]) m[r.date] = []; m[r.date].push(r); });
    return Object.entries(m).sort(([a], [b]) => b.localeCompare(a));
  }, [myReports]);

  /* Edit state */
  const [editingId, setEditingId] = useState(null);
  const [editForm, setEditForm] = useState({});
  const inpE = { width: "100%", padding: "7px 10px", borderRadius: 6, border: `1px solid ${C.border}`, background: "#F8F5F0", color: "#0A0A0A", fontSize: 11, outline: "none", boxSizing: "border-box" };

  const startEdit = (r) => {
    if (!isReportEditable(r.date)) return;
    setEditingId(r.id);
    setEditForm({ project: r.project || "", jiraNo: r.jiraNo || "", task: r.task || "", location: r.location || "", minutes: String(r.minutes || ""), description: r.description || "", date: r.date || "" });
  };
  const saveEdit = (id) => {
    /* Block saving with an empty date — keeps the edit form open so the user can fix it */
    if (!editForm.date) return;
    if (editReport) editReport(id, { project: editForm.project, jiraNo: editForm.jiraNo, task: editForm.task, location: editForm.location, minutes: parseInt(editForm.minutes) || 0, description: editForm.description, date: editForm.date });
    setEditingId(null);
  };

  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 18 }}>
      {showExport && <ReportExportModal role="employee" user={user} reports={reports} users={users} onClose={() => setShowExport(false)} />}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: "14px 18px", display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A" }}> Filter Reports</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>View your submissions by date range</div>
        </div>
        <div style={{ display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
          <DateFilter filter={filter} setFilter={setFilter} customFrom={customFrom} setCustomFrom={setCustomFrom} customTo={customTo} setCustomTo={setCustomTo} />
          <button onClick={() => setShowExport(true)}
            style={{ padding: "7px 14px", borderRadius: 8, border: `1px solid ${C.green}50`, background: `${C.green}12`, color: C.green, fontSize: 11, fontWeight: 700, cursor: "pointer", fontFamily: MONO, display: "flex", alignItems: "center", gap: 6, whiteSpace: "nowrap" }}
            onMouseEnter={e => { e.currentTarget.style.background = `${C.green}22`; }}
            onMouseLeave={e => { e.currentTarget.style.background = `${C.green}12`; }}>
            ⬇️ Download Report
          </button>
        </div>
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 14 }}>
        <StatCard icon="📋" label="Reports"    value={myReports.length}               sub="Submissions"       color={C.accent} />
        <StatCard icon="📅" label="Days Active" value={daysWithReports}               sub="Days with entries" color={C.green} />
        <StatCard icon="⏱️"  label="Hours"      value={fmtMins(totalMins)} sub="Total logged"   color={C.cyan} />
      </div>
      {byDate.length === 0 && <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: "48px", textAlign: "center", color: C.muted, fontSize: 13 }}>No reports found. Use Log Time to submit your first entry!</div>}
      {byDate.map(([date, reps]) => (
        <div key={date} style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, overflow: "hidden" }}>
          <div style={{ padding: "10px 16px", borderBottom: `1px solid ${C.border}`, background: "rgba(59,130,246,.04)", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
            <span style={{ fontFamily: SYNE, fontSize: 12, fontWeight: 700, color: date === DEMO_TODAY ? C.accent : C.dim }}>{date === DEMO_TODAY ? " Today" : ""} {fmtDay(date)}</span>
            <div style={{ display: "flex", gap: 8 }}>
              <span style={{ fontSize: 11, color: C.muted, fontFamily: MONO }}>{reps.length} {reps.length === 1 ? "entry" : "entries"}</span>
              <span style={{ fontSize: 11, color: C.cyan, fontFamily: MONO }}>{fmtMins(reps.reduce((s, r) => s + r.minutes, 0))}</span>
            </div>
          </div>
          <div style={{ padding: "10px 14px", display: "flex", flexDirection: "column", gap: 8 }}>
            {reps.map(r => (
              editingId === r.id ? (
                <div key={r.id} style={{ background: "#F5F1EC", border: `1px solid ${C.accent}40`, borderRadius: 9, padding: "11px 14px" }}>
                  <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 9 }}>
                    <div style={{ fontSize: 11, fontWeight: 600, color: C.accent, fontFamily: MONO }}> Editing — {fmtDate(r.date)}</div>
                    <button onClick={() => setEditingId(null)} style={{ background: "transparent", border: "none", color: C.muted, fontSize: 14, cursor: "pointer" }}>×</button>
                  </div>
                  <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                    <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8 }}>
                      <div>
                        <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>PROJECT</div>
                        <input type="text" value={editForm.project} onChange={e => setEditForm(f => ({ ...f, project: e.target.value }))} style={inpE} />
                      </div>
                      <div>
                        <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>JIRA NO</div>
                        <input type="text" value={editForm.jiraNo || ""} onChange={e => setEditForm(f => ({ ...f, jiraNo: e.target.value }))} style={inpE} />
                      </div>
                      <div>
                        <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>LOCATION</div>
                        <select value={editForm.location} onChange={e => setEditForm(f => ({ ...f, location: e.target.value }))} style={inpE}>
                          {LOG_LOC_OPTS.map(l => <option key={l} value={l}>{FL[l] || ""} {l}</option>)}
                        </select>
                      </div>
                    </div>
                    <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8 }}>
                      <div>
                        <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>TASK</div>
                        <select value={editForm.task} onChange={e => setEditForm(f => ({ ...f, task: e.target.value }))} style={inpE}>
                          {TASK_OPTS.map(t => <option key={t} value={t}>{TICO[t] || ""} {t}</option>)}
                        </select>
                      </div>
                      <div>
                        <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>DATE</div>
                        <input type="date" value={editForm.date} onChange={e => setEditForm(f => ({ ...f, date: e.target.value }))} max={DEMO_TODAY} style={{ ...inpE, cursor: "pointer", fontFamily: MONO }} />
                      </div>
                      <div>
                        <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>MINUTES</div>
                        <input type="number" value={editForm.minutes} onChange={e => setEditForm(f => ({ ...f, minutes: e.target.value }))} style={inpE} />
                      </div>
                    </div>
                    <div>
                      <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>DESCRIPTION</div>
                      <textarea rows={2} value={editForm.description} onChange={e => setEditForm(f => ({ ...f, description: e.target.value }))} style={{ ...inpE, resize: "vertical", lineHeight: 1.5 }} />
                    </div>
                    <div style={{ display: "flex", gap: 7 }}>
                      <button onClick={() => setEditingId(null)} style={{ flex: 1, padding: "7px", borderRadius: 6, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 11, fontWeight: 600, cursor: "pointer" }}>Cancel</button>
                      <button onClick={() => saveEdit(r.id)} disabled={!editForm.date} title={!editForm.date ? "Date is required" : ""} style={{ flex: 2, padding: "7px", borderRadius: 6, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 11, fontWeight: 700, fontFamily: SYNE, cursor: editForm.date ? "pointer" : "not-allowed", opacity: editForm.date ? 1 : .5 }}> Save Changes</button>
                    </div>
                  </div>
                </div>
              ) : (
                <div key={r.id} style={{ background: "#F5F1EC", border: `1px solid ${C.border}`, borderRadius: 9, padding: "11px 14px" }}>
                  <div style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", marginBottom: 5 }}>
                    <div style={{ fontSize: 12, fontWeight: 600, color: "#0A0A0A" }}>{r.project || r.task || "Work Entry"}</div>
                    <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                      <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                        <span style={{ fontSize: 10, padding: "2px 8px", borderRadius: 6, background: `${C.accent}15`, color: C.accent, fontFamily: MONO, border: `1px solid ${C.accent}25` }}>{r.task}</span>
                        <span style={{ fontSize: 11, color: C.cyan, fontFamily: MONO, fontWeight: 600 }}>{r.minutes}m</span>
                      </div>
                      {isReportEditable(r.date) ? (
                        <button
                          onClick={() => startEdit(r)}
                          style={{ padding: "2px 9px", borderRadius: 5, border: `1px solid ${C.border}`, background: "transparent", color: C.muted, fontSize: 10, cursor: "pointer", fontFamily: MONO }}
                          onMouseEnter={e => { e.currentTarget.style.borderColor = C.accent; e.currentTarget.style.color = C.accent; }}
                          onMouseLeave={e => { e.currentTarget.style.borderColor = C.border; e.currentTarget.style.color = C.muted; }}
                        > Edit</button>
                      ) : (
                        <span title="Reports older than 30 days cannot be edited" style={{ padding: "2px 9px", borderRadius: 5, border: `1px solid ${C.border}`, color: C.muted, fontSize: 10, fontFamily: MONO, opacity: .55 }}> Locked</span>
                      )}
                    </div>
                  </div>
                  <div style={{ display: "flex", gap: 12, alignItems: "center", marginBottom: 4 }}>
                    <span style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{r.location}</span>
                    {r.jiraNo && <span style={{ fontSize: 10, color: C.amber, fontFamily: MONO, fontWeight: 600 }}>JIRA: {r.jiraNo}</span>}
                  </div>
                  <div style={{ fontSize: 11, color: C.dim, lineHeight: 1.4 }}>{r.description}</div>
                </div>
              )
            ))}
          </div>
        </div>
      ))}
    </div>
  );
}

/*  ANALYTICS PAGE  */
function AnalyticsPage({ role, user, reports, users }) {
  const myReports = role === "employee" ? reports.filter(r => r.userId === user.id) : role === "lead" ? reports.filter(r => r.leadId === user.leadId) : reports;

  /*  Dynamic current Mon-Sun week dates  */
  const weekStart = new Date(_today);
  const dow = _today.getDay();
  weekStart.setDate(_today.getDate() - (dow === 0 ? 6 : dow - 1));
  const weekDates  = Array.from({ length: 7 }, (_, i) => { const d = new Date(weekStart); d.setDate(weekStart.getDate() + i); return _fmt(d); });
  const weekData = ["Mon","Tue","Wed","Thu","Fri","Sat","Sun"].map((label, i) => ({
    day: label,
    reports: myReports.filter(r => r.date === weekDates[i]).length,
    minutes: myReports.filter(r => r.date === weekDates[i]).reduce((s, r) => s + r.minutes, 0)
  }));

  const taskData = TASK_OPTS.map(t => ({ name: t, value: myReports.filter(r => r.task === t).length }));
  const locData  = LOG_LOC_OPTS.map(l => ({ name: l, value: myReports.filter(r => r.location === l).length }));

  /*  Team report breakdown from live users state  */
  const allTeams = [...new Set(users.filter(u => u.role === "employee").map(u => u.team).filter(Boolean))].sort();
  const teamData = role === "admin" ? allTeams.map(team => {
    const teamEmpIds = new Set(users.filter(u => u.role === "employee" && u.team === team).map(u => u.id));
    return { name: team, value: myReports.filter(r => teamEmpIds.has(r.userId)).length };
  }) : null;
  /* One fixed colour per task type (6 types  6 distinct hues) so no two slices
     share a colour. "Time Off" gets the same neutral slate as "Leave". */
  const TASK_COLOR_MAP = {
    "New Development": "#3B82F6", // blue
    "Support":         "#10B981", // green
    "Maintenance":     "#F59E0B", // amber
    "Research":        "#8B5CF6", // violet
    "Meeting":         "#EC4899", // pink
    "Time Off":        "#94A3B8", // slate (neutral)
  };
  const TASK_FALLBACK = ["#3B82F6", "#10B981", "#F59E0B", "#8B5CF6", "#EC4899", "#94A3B8"];
  /* One fixed, visually-distinct colour per location (8 locations  8 hues spread
     around the wheel) so no two slices ever share a colour. "Leave" gets a neutral
     slate to read clearly as "not a work location". */
  const LOC_COLOR_MAP = {
    "Asia":    "#3B82F6", // blue
    "US":      "#EF4444", // red
    "UK-IW":   "#F59E0B", // amber
    "UK-TJC":  "#14B8A6", // teal
    "Germany": "#8B5CF6", // violet
    "MFS":     "#EC4899", // pink
    "Global":  "#84CC16", // lime
    "Leave":   "#94A3B8", // slate (neutral)
  };
  const LOC_FALLBACK = ["#3B82F6", "#EF4444", "#F59E0B", "#14B8A6", "#8B5CF6", "#EC4899", "#84CC16", "#94A3B8"];

  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 18 }}>
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
        <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, padding: "16px 18px" }}>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>📈 Weekly Trend</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 12 }}>Reports submitted per day  this week</div>
          <ResponsiveContainer width="100%" height={180}>
            <LineChart data={weekData}>
              <CartesianGrid strokeDasharray="3 3" stroke={C.border} />
              <XAxis dataKey="day" tick={{ fill: C.muted, fontSize: 10, fontFamily: MONO }} axisLine={{ stroke: C.border }} />
              <YAxis allowDecimals={false} tick={{ fill: C.muted, fontSize: 10, fontFamily: MONO }} axisLine={{ stroke: C.border }} />
              <Tooltip content={<ChartTooltip />} />
              <Line type="monotone" dataKey="reports" stroke={C.accent} strokeWidth={2} dot={{ fill: C.accent, r: 3 }} />
            </LineChart>
          </ResponsiveContainer>
        </div>
        {role === "admin" && teamData ? (
          <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, padding: "16px 18px" }}>
            <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>👥 By Team</div>
            <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 12 }}>Total reports per team</div>
            <ResponsiveContainer width="100%" height={180}>
              <BarChart data={teamData}>
                <CartesianGrid strokeDasharray="3 3" stroke={C.border} />
                <XAxis dataKey="name" tick={{ fill: C.muted, fontSize: 10, fontFamily: MONO }} axisLine={{ stroke: C.border }} />
                <YAxis allowDecimals={false} tick={{ fill: C.muted, fontSize: 10, fontFamily: MONO }} axisLine={{ stroke: C.border }} />
                <Tooltip content={<ChartTooltip />} />
                <Bar dataKey="value" radius={[4, 4, 0, 0]}>
                  {teamData.map((_, i) => <Cell key={i} fill={AVC[i % AVC.length][0]} />)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          </div>
        ) : (
          <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, padding: "16px 18px" }}>
            <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>⏱️ Time by Day</div>
            <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 12 }}>Minutes logged per day</div>
            <ResponsiveContainer width="100%" height={180}>
              <BarChart data={weekData}>
                <CartesianGrid strokeDasharray="3 3" stroke={C.border} />
                <XAxis dataKey="day" tick={{ fill: C.muted, fontSize: 10, fontFamily: MONO }} axisLine={{ stroke: C.border }} />
                <YAxis allowDecimals={false} tick={{ fill: C.muted, fontSize: 10, fontFamily: MONO }} axisLine={{ stroke: C.border }} />
                <Tooltip content={<ChartTooltip />} />
                <Bar dataKey="minutes" fill={C.accent2} radius={[4, 4, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        )}
        <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, padding: "16px 18px" }}>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>🧩 Task Breakdown</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 10 }}>Work category distribution</div>
          <ResponsiveContainer width="100%" height={260}>
            <PieChart>
              <Pie data={taskData} cx="50%" cy="42%" innerRadius={55} outerRadius={85} dataKey="value">
                {taskData.map((d, i) => <Cell key={i} fill={TASK_COLOR_MAP[d.name] || TASK_FALLBACK[i % TASK_FALLBACK.length]} />)}
              </Pie>
              <Tooltip content={<ChartTooltip />} />
              <Legend iconType="circle" iconSize={8} verticalAlign="bottom" align="center" wrapperStyle={{ paddingTop: 16, fontSize: 11, lineHeight: "22px" }} formatter={v => <span style={{ color: C.dim, fontSize: 11 }}>{v}</span>} />
            </PieChart>
          </ResponsiveContainer>
        </div>
        <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, padding: "16px 18px" }}>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>🌐 Location Spread</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 10 }}>Report origin distribution</div>
          <ResponsiveContainer width="100%" height={260}>
            <PieChart>
              <Pie data={locData} cx="50%" cy="42%" innerRadius={55} outerRadius={85} dataKey="value">
                {locData.map((d, i) => <Cell key={i} fill={LOC_COLOR_MAP[d.name] || LOC_FALLBACK[i % LOC_FALLBACK.length]} />)}
              </Pie>
              <Tooltip content={<ChartTooltip />} />
              <Legend iconType="circle" iconSize={8} verticalAlign="bottom" align="center" wrapperStyle={{ paddingTop: 16, fontSize: 11, lineHeight: "22px" }} formatter={v => <span style={{ color: C.dim, fontSize: 11 }}>{v}</span>} />
            </PieChart>
          </ResponsiveContainer>
        </div>
      </div>
    </div>
  );
}

/*  PROFILE PAGE  */
function ProfilePage({ user, role, users, setUsers, setUser }) {
  const team = user.team || (role === "admin" ? "All Teams" : "");
  const pos  = user.pos  || (role === "lead" ? "Team Lead" : role === "admin" ? "Super Admin" : "");

  /*  Editable fields  */
  const [editForm, setEditForm] = useState({ pos: user.pos || "", role: user.role || role, status: user.status || "active" });
  const [editing,  setEditing]  = useState(false);
  const [saving,   setSaving]   = useState(false);
  const [saved,    setSaved]    = useState(false);
  const [editErr,  setEditErr]  = useState("");

  const inp = { width: "100%", padding: "8px 11px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none", boxSizing: "border-box" };

  const handleSave = async () => {
    if (!editForm.pos.trim()) { setEditErr("Position cannot be empty"); return; }
    setSaving(true); setEditErr("");
    try {
      const updated = { ...user, pos: editForm.pos.trim(), role: editForm.role, status: editForm.status };
      setUsers(prev => prev.map(u => u.id === user.id ? updated : u));
      if (setUser) setUser(updated);
      setSaved(true);
      setEditing(false);
      setTimeout(() => setSaved(false), 3000);
    } catch (e) {
      setEditErr("Failed to save. Try again.");
    } finally {
      setSaving(false);
    }
  };

  return (
    <div style={{ padding: 24, maxWidth: 820, margin: "0 auto" }}>
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, overflow: "hidden" }}>
        <div style={{ height: 100, background: "linear-gradient(135deg,#3B82F6 0%,#6366F1 50%,#EC4899 100%)", position: "relative" }}>
          <div style={{ position: "absolute", bottom: -36, left: 26, width: 72, height: 72, borderRadius: 16, background: role === "admin" ? GRAD_ADMIN : role === "lead" ? GRAD_LEAD : GRAD_EMP, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 24, fontWeight: 700, color: "#fff", border: `4px solid ${C.card}` }}>{user.avatar}</div>
        </div>
        <div style={{ padding: "48px 26px 26px" }}>
          <div style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", marginBottom: 22 }}>
            <div>
              <div style={{ fontFamily: SYNE, fontSize: 22, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>{user.name}</div>
              <div style={{ fontSize: 12, color: C.accent, fontFamily: MONO, textTransform: "capitalize", marginBottom: 3 }}>{user.role || role}</div>
              <div style={{ fontSize: 15, color: C.dim }}>{user.email || ""}</div>
            </div>
            <div style={{ display: "flex", gap: 8, alignItems: "center", flexShrink: 0 }}>
              {saved && <span style={{ fontSize: 11, color: C.green, fontFamily: MONO, background: `${C.green}15`, padding: "4px 10px", borderRadius: 7 }}> Saved</span>}
              {role === "admin" && (!editing
                ? <button onClick={() => { setEditing(true); setEditForm({ pos: user.pos || pos, role: user.role || role, status: user.status || "active" }); setEditErr(""); }}
                    style={{ padding: "7px 16px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer", fontFamily: MONO }}>
                     Edit Profile
                  </button>
                : <>
                    <button onClick={() => setEditing(false)} style={{ padding: "7px 14px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.muted, fontSize: 12, fontWeight: 600, cursor: "pointer", fontFamily: MONO }}>Cancel</button>
                    <button onClick={handleSave} disabled={saving} style={{ padding: "7px 16px", borderRadius: 8, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 12, fontWeight: 700, cursor: saving ? "wait" : "pointer", fontFamily: MONO, opacity: saving ? .7 : 1 }}>
                      {saving ? "Saving" : " Save"}
                    </button>
                  </>
              )}
            </div>
          </div>

          {editErr && <div style={{ background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red, marginBottom: 12 }}> {editErr}</div>}

          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>

            {/* TEAM  read-only always */}
            <div style={{ background: "#F5F1EC", border: `1px solid ${C.border}`, borderRadius: 9, padding: "11px 14px" }}>
              <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 3 }}>TEAM</div>
              <div style={{ fontSize: 13, fontWeight: 600, color: "#0A0A0A" }}>{team}</div>
            </div>

            {/* POSITION  editable */}
            <div style={{ background: editing ? "#FAF7F4" : "#F5F1EC", border: `1px solid ${editing ? C.accent : C.border}`, borderRadius: 9, padding: "11px 14px", transition: "all .2s" }}>
              <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 5 }}>POSITION {editing && <span style={{ color: C.accent }}></span>}</div>
              {editing
                ? <input value={editForm.pos} onChange={e => setEditForm(f => ({ ...f, pos: e.target.value }))} style={{ ...inp, padding: "4px 8px", fontSize: 13, fontWeight: 600 }} placeholder="e.g. Senior Developer" />
                : <div style={{ fontSize: 13, fontWeight: 600, color: "#0A0A0A" }}>{pos}</div>
              }
            </div>

            {/* ROLE  editable (admin can change their own role only if there's another admin) */}
            <div style={{ background: editing ? "#FAF7F4" : "#F5F1EC", border: `1px solid ${editing ? C.accent : C.border}`, borderRadius: 9, padding: "11px 14px", transition: "all .2s" }}>
              <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 5 }}>ROLE {editing && <span style={{ color: C.accent }}></span>}</div>
              {editing
                ? <select value={editForm.role} onChange={e => setEditForm(f => ({ ...f, role: e.target.value }))} style={{ ...inp, padding: "4px 8px", fontSize: 13, fontWeight: 600 }}>
                    <option value="employee">Employee</option>
                    <option value="lead">Lead</option>
                    <option value="admin">Admin</option>
                  </select>
                : <div style={{ fontSize: 13, fontWeight: 600, color: "#0A0A0A" }}>{(user.role || role).charAt(0).toUpperCase() + (user.role || role).slice(1)}</div>
              }
            </div>

            {/* STATUS  editable */}
            <div style={{ background: editing ? "#FAF7F4" : "#F5F1EC", border: `1px solid ${editing ? C.accent : C.border}`, borderRadius: 9, padding: "11px 14px", transition: "all .2s" }}>
              <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 5 }}>STATUS {editing && <span style={{ color: C.accent }}></span>}</div>
              {editing
                ? <select value={editForm.status} onChange={e => setEditForm(f => ({ ...f, status: e.target.value }))} style={{ ...inp, padding: "4px 8px", fontSize: 13, fontWeight: 600 }}>
                    <option value="active">Active</option>
                    <option value="inactive">Inactive</option>
                  </select>
                : <div style={{ fontSize: 13, fontWeight: 600, color: user.status === "inactive" ? C.red : C.green }}>
                    {(user.status || "active").charAt(0).toUpperCase() + (user.status || "active").slice(1)}
                  </div>
              }
            </div>

          </div>
        </div>
      </div>
    </div>
  );
}

/*  SETTINGS PAGE  */
function SettingsPage({ user, role, users, setUsers, setUser }) {
  /* Admin profile edit state */
  const [profileForm, setProfileForm] = useState({ name: user.name || "", email: user.email || "" });
  const [profileErr,  setProfileErr]  = useState("");
  const [profileDone, setProfileDone] = useState(false);

  /* Change password state */
  const [pwForm, setPwForm] = useState({ current: "", next: "", confirm: "" });
  const [pwErr, setPwErr] = useState("");
  const [pwDone, setPwDone] = useState(false);
  const [showPwCurrent, setShowPwCurrent] = useState(false);
  const [showPwNext,    setShowPwNext]    = useState(false);
  const [showPwConfirm, setShowPwConfirm] = useState(false);

  /* Forgot password flow */
  const [showForgot, setShowForgot] = useState(false);
  const [fpStep, setFpStep] = useState(1);
  const [fpEmail, setFpEmail] = useState("");
  const [fpNew, setFpNew] = useState("");
  const [fpConfirm, setFpConfirm] = useState("");
  const [fpErr, setFpErr] = useState("");
  const [fpDone, setFpDone] = useState(false);
  const [showFpNew,     setShowFpNew]     = useState(false);
  const [showFpConfirm, setShowFpConfirm] = useState(false);

  const handleSaveProfile = async () => {
    setProfileErr("");
    if (!profileForm.name.trim()) { setProfileErr("Name is required"); return; }
    if (!profileForm.email.trim() || !profileForm.email.includes("@")) { setProfileErr("Valid email required"); return; }
    if (!isValidCorpEmail(profileForm.email)) { setProfileErr(DOMAIN_ERR); return; }
    if (users.some(u => u.id !== user.id && u.email.toLowerCase() === profileForm.email.trim().toLowerCase())) {
      setProfileErr("This email is already registered to another account"); return;
    }
    const newAvatar = getInitials(profileForm.name.trim());
    const updatedUser = { ...user, name: profileForm.name.trim(), email: profileForm.email.trim().toLowerCase(), avatar: newAvatar };
    try {
      /* Call the dedicated endpoint  plain SQL UPDATE handles Email FK CASCADE
         correctly, unlike the MERGE used by dbSyncUsers.                       */
      await dbUpdateProfile(user.id, {
        name:   updatedUser.name,
        email:  updatedUser.email,
        pos:    user.pos || "",
        avatar: newAvatar,
      });
    } catch (err) {
      setProfileErr(err.message || "Failed to save. Try again.");
      return;
    }
    /* Update React state */
    setUsers(prev => prev.map(u => u.id === user.id ? updatedUser : u));
    if (setUser) setUser(updatedUser);
    /* Persist updated session to localStorage so refresh shows the new email */
    try { localStorage.setItem("wp_session", JSON.stringify(updatedUser)); } catch (_) {}
    setProfileDone(true);
    setTimeout(() => setProfileDone(false), 3000);
  };

  const handleChangePassword = async () => {
    setPwErr("");
    if (!pwForm.current) { setPwErr("Enter your current password"); return; }
    if (!pwForm.next || pwForm.next.length < PW_MIN) { setPwErr(PW_ERR_LEN); return; }
    if (!PW_REGEX.test(pwForm.next)) { setPwErr(PW_ERR_CHR); return; }
    if (pwForm.next !== pwForm.confirm) { setPwErr("New passwords do not match"); return; }
    if (pwForm.next === pwForm.current) { setPwErr("New password must differ from current password"); return; }
    try {
      await dbChangePassword(user.id, pwForm.current, pwForm.next);
      setPwDone(true);
      setPwForm({ current: "", next: "", confirm: "" });
      setTimeout(() => setPwDone(false), 3000);
    } catch (err) {
      setPwErr(err.message || "Password change failed. Please try again.");
    }
  };

  const openForgot = () => {
    setShowForgot(true); setFpStep(1);
    setFpEmail(""); setFpNew(""); setFpConfirm(""); setFpErr(""); setFpDone(false);
  };
  const closeForgot = () => { setShowForgot(false); setFpStep(1); setFpErr(""); setFpDone(false); };

  const handleFpVerify = () => {
    setFpErr("");
    if (!fpEmail.trim()) { setFpErr("Enter your registered email address"); return; }
    if (fpEmail.trim().toLowerCase() !== user.email.toLowerCase()) { setFpErr("Email does not match your account"); return; }
    setFpStep(2);
  };

  const handleFpReset = async () => {
    setFpErr("");
    if (!fpNew || fpNew.length < PW_MIN) { setFpErr(PW_ERR_LEN); return; }
    if (!PW_REGEX.test(fpNew)) { setFpErr(PW_ERR_CHR); return; }
    if (fpNew !== fpConfirm) { setFpErr("Passwords do not match"); return; }
    try {
      await dbUpdatePassword(user.id, fpNew);
      setFpDone(true);
      setTimeout(() => closeForgot(), 2500);
    } catch (err) {
      setFpErr("Password reset failed. Please try again.");
    }
  };

  const inp = { width: "100%", padding: "9px 12px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none", boxSizing: "border-box" };
  const profileEmailDupe = profileForm.email.trim() &&
    users.some(u => u.id !== user.id && u.email.toLowerCase() === profileForm.email.trim().toLowerCase());

  return (
    <div style={{ padding: 24, maxWidth: 600, margin: "0 auto", display: "flex", flexDirection: "column", gap: 18 }}>

      {/*  Admin Edit Profile (name & email)  */}
      {role === "admin" && (
        <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, overflow: "hidden" }}>
          <div style={{ padding: "14px 22px", borderBottom: `1px solid ${C.border}`, background: "linear-gradient(135deg,rgba(245,158,11,.08),rgba(239,68,68,.05))" }}>
            <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A" }}> Edit Profile</div>
            <div style={{ fontSize: 11, color: C.muted, marginTop: 2 }}>Update your administrator name and email address</div>
          </div>
          <div style={{ padding: "18px 22px", display: "flex", flexDirection: "column", gap: 13 }}>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
              <div>
                <div style={{ fontSize: 10, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 5 }}>FULL NAME</div>
                <input
                  type="text"
                  placeholder="Your full name"
                  value={profileForm.name}
                  onChange={e => setProfileForm(f => ({ ...f, name: e.target.value }))}
                  style={inp}
                />
              </div>
              <div>
                <div style={{ fontSize: 10, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 5 }}>EMAIL ADDRESS</div>
                <input
                  type="email"
                  placeholder="admin@workpulse.io"
                  value={profileForm.email}
                  onChange={e => setProfileForm(f => ({ ...f, email: e.target.value }))}
                  style={{ ...inp, borderColor: profileEmailDupe ? C.red : C.border, background: profileEmailDupe ? `${C.red}08` : inp.background }}
                />
                {profileEmailDupe && (
                  <div style={{ marginTop: 4, fontSize: 10, color: C.red, fontFamily: MONO }}>
                     Already registered to another account
                  </div>
                )}
              </div>
            </div>
            {profileErr && (
              <div style={{ background: "rgba(239,68,68,.1)", border: `1px solid ${C.red}35`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red }}> {profileErr}</div>
            )}
            {profileDone && (
              <div style={{ background: "rgba(16,185,129,.1)", border: `1px solid ${C.green}35`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.green }}> Profile updated! Database synced automatically.</div>
            )}
            <button onClick={handleSaveProfile}
              style={{ padding: "11px", borderRadius: 8, border: "none", background: GRAD_ADMIN, color: "#fff", fontSize: 13, fontWeight: 700, fontFamily: SYNE, cursor: "pointer", marginTop: 2 }}>
               Save Profile
            </button>
          </div>
        </div>
      )}

      {/* Change Password  for all roles */}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, overflow: "hidden" }}>
          <div style={{ padding: "14px 22px", borderBottom: `1px solid ${C.border}`, background: "linear-gradient(135deg,rgba(59,130,246,.08),rgba(99,102,241,.05))" }}>
            <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A" }}>🔐 Change Password</div>
            <div style={{ fontSize: 11, color: C.muted, marginTop: 2 }}>{role === "admin" ? "Update your administrator account password" : `Update the password provided to you by your ${role === "employee" ? "Lead or Admin" : "Admin"}`}</div>
          </div>
          <div style={{ padding: "18px 22px", display: "flex", flexDirection: "column", gap: 13 }}>
            <div>
              <div style={{ fontSize: 10, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 5 }}>CURRENT PASSWORD</div>
              <div style={{ position: "relative" }}>
                <input type={showPwCurrent ? "text" : "password"} placeholder="Enter your current password" value={pwForm.current}
                  onChange={e => setPwForm(f => ({ ...f, current: e.target.value }))}
                  style={{ ...inp, paddingRight: 36 }} />
                <button onClick={() => setShowPwCurrent(v => !v)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", fontSize: 15, color: C.muted, padding: 0, lineHeight: 1 }}>{showPwCurrent ? <EyeOffIcon /> : <EyeIcon />}</button>
              </div>
              <button onClick={openForgot}
                style={{ background: "none", border: "none", color: C.accent, fontSize: 11, cursor: "pointer", fontFamily: MONO, marginTop: 6, padding: 0, textDecoration: "underline" }}>
                Forgot password?
              </button>
            </div>
            <div>
              <div style={{ fontSize: 10, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 5 }}>NEW PASSWORD</div>
              <div style={{ position: "relative" }}>
                <input type={showPwNext ? "text" : "password"} placeholder="At least 6 characters" value={pwForm.next}
                  onChange={e => setPwForm(f => ({ ...f, next: e.target.value }))}
                  style={{ ...inp, paddingRight: 36 }} />
                <button onClick={() => setShowPwNext(v => !v)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", fontSize: 15, color: C.muted, padding: 0, lineHeight: 1 }}>{showPwNext ? <EyeOffIcon /> : <EyeIcon />}</button>
              </div>
            </div>
            <div>
              <div style={{ fontSize: 10, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 5 }}>CONFIRM NEW PASSWORD</div>
              <div style={{ position: "relative" }}>
                <input type={showPwConfirm ? "text" : "password"} placeholder="Re-enter new password" value={pwForm.confirm}
                  onChange={e => setPwForm(f => ({ ...f, confirm: e.target.value }))}
                  style={{ ...inp, paddingRight: 36 }} />
                <button onClick={() => setShowPwConfirm(v => !v)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", fontSize: 15, color: C.muted, padding: 0, lineHeight: 1 }}>{showPwConfirm ? <EyeOffIcon /> : <EyeIcon />}</button>
              </div>
            </div>
            {pwErr && (
              <div style={{ background: "rgba(239,68,68,.1)", border: `1px solid ${C.red}35`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red }}> {pwErr}</div>
            )}
            <button onClick={handleChangePassword} disabled={pwDone}
              style={{ padding: "11px", borderRadius: 8, border: "none", background: pwDone ? C.green : GRAD_ACC, color: "#fff", fontSize: 13, fontWeight: 700, fontFamily: SYNE, cursor: pwDone ? "default" : "pointer", marginTop: 2, transition: "background .2s" }}>
              {pwDone ? " Password Updated!" : " Update Password"}
            </button>
          </div>
      </div>

      {/*  Forgot Password Modal  */}
      {showForgot && (
        <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.45)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 16 }}
          onClick={e => { if (e.target === e.currentTarget) closeForgot(); }}>
          <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 16, width: "100%", maxWidth: 420, overflow: "hidden" }}>

            {/* Modal header */}
            <div style={{ padding: "14px 20px", borderBottom: `1px solid ${C.border}`, background: "linear-gradient(135deg,rgba(99,102,241,.1),rgba(59,130,246,.07))", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div>
                <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A" }}> Reset Password</div>
                <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginTop: 2 }}>
                  Step {fpStep} of 2  {fpStep === 1 ? "Verify your identity" : "Set a new password"}
                </div>
              </div>
              <button onClick={closeForgot} style={{ background: "transparent", border: "none", color: C.muted, fontSize: 18, cursor: "pointer", lineHeight: 1 }}>×</button>
            </div>

            {/* Step indicator */}
            <div style={{ display: "flex", height: 3 }}>
              <div style={{ flex: 1, background: C.accent }} />
              <div style={{ flex: 1, background: fpStep === 2 ? C.accent : C.border, transition: "background .3s" }} />
            </div>

            <div style={{ padding: "20px" }}>
              {fpDone ? (
                <div style={{ textAlign: "center", padding: "20px 0" }}>
                  <div style={{ fontSize: 44, marginBottom: 12 }}>✅</div>
                  <div style={{ fontFamily: SYNE, fontSize: 16, fontWeight: 700, color: C.green, marginBottom: 6 }}>Password Reset!</div>
                  <div style={{ fontSize: 12, color: C.muted }}>Your password has been updated successfully. Use it on your next login.</div>
                </div>
              ) : fpStep === 1 ? (
                /* Step 1: verify email */
                <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
                  <div style={{ background: `${C.accent}10`, border: `1px solid ${C.accent}25`, borderRadius: 8, padding: "10px 13px", fontSize: 11, color: C.dim, lineHeight: 1.6 }}>
                     Enter the registered email address linked to your account to verify your identity.
                  </div>
                  <div>
                    <div style={{ fontSize: 10, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 5 }}>REGISTERED EMAIL</div>
                    <input type="email" placeholder={`e.g. ${user.email}`} value={fpEmail}
                      onChange={e => setFpEmail(e.target.value)}
                      onKeyDown={e => e.key === "Enter" && handleFpVerify()}
                      style={inp} />
                  </div>
                  {fpErr && <div style={{ background: "rgba(239,68,68,.1)", border: `1px solid ${C.red}35`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red }}> {fpErr}</div>}
                  <div style={{ display: "flex", gap: 8, marginTop: 2 }}>
                    <button onClick={closeForgot} style={{ flex: 1, padding: "10px", borderRadius: 7, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>Cancel</button>
                    <button onClick={handleFpVerify} style={{ flex: 2, padding: "10px", borderRadius: 7, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 12, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}> Verify Email</button>
                  </div>
                </div>
              ) : (
                /* Step 2: set new password */
                <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
                  <div style={{ background: `${C.green}10`, border: `1px solid ${C.green}25`, borderRadius: 8, padding: "10px 13px", fontSize: 11, color: C.green }}>
                     Identity verified  <span style={{ fontFamily: MONO }}>{fpEmail}</span>
                  </div>
                  <div>
                    <div style={{ fontSize: 10, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 5 }}>NEW PASSWORD</div>
                    <div style={{ position: "relative" }}>
                      <input type={showFpNew ? "text" : "password"} placeholder="At least 6 characters" value={fpNew}
                        onChange={e => setFpNew(e.target.value)}
                        style={{ ...inp, paddingRight: 36 }} />
                      <button onClick={() => setShowFpNew(v => !v)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", fontSize: 15, color: C.muted, padding: 0, lineHeight: 1 }}>{showFpNew ? <EyeOffIcon /> : <EyeIcon />}</button>
                    </div>
                  </div>
                  <div>
                    <div style={{ fontSize: 10, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 5 }}>CONFIRM NEW PASSWORD</div>
                    <div style={{ position: "relative" }}>
                      <input type={showFpConfirm ? "text" : "password"} placeholder="Re-enter new password" value={fpConfirm}
                        onChange={e => setFpConfirm(e.target.value)}
                        onKeyDown={e => e.key === "Enter" && handleFpReset()}
                        style={{ ...inp, paddingRight: 36 }} />
                      <button onClick={() => setShowFpConfirm(v => !v)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", fontSize: 15, color: C.muted, padding: 0, lineHeight: 1 }}>{showFpConfirm ? <EyeOffIcon /> : <EyeIcon />}</button>
                    </div>
                  </div>
                  {fpErr && <div style={{ background: "rgba(239,68,68,.1)", border: `1px solid ${C.red}35`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red }}> {fpErr}</div>}
                  <div style={{ display: "flex", gap: 8, marginTop: 2 }}>
                    <button onClick={() => { setFpStep(1); setFpErr(""); }} style={{ flex: 1, padding: "10px", borderRadius: 7, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer" }}> Back</button>
                    <button onClick={handleFpReset} style={{ flex: 2, padding: "10px", borderRadius: 7, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 12, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}> Reset Password</button>
                  </div>
                </div>
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

/*  LOG TIME PAGE  */
function LogTimePage({ user, users, addReport }) {
  return (
    <div style={{ padding: 24, maxWidth: 640, margin: "0 auto" }}>
      <LogTimeForm user={user} users={users} addReport={addReport} />
    </div>
  );
}

/*  TEAMS PAGE  */
function TeamsPage({ reports, users, setUsers, role }) {
  const [expanded,    setExpanded]   = useState({});
  const [editingId,   setEditingId]  = useState(null);
  const [draftName,   setDraftName]  = useState("");
  const [renameErr,   setRenameErr]  = useState("");
  const [renameBusy,  setRenameBusy] = useState(false);
  const [renameOk,    setRenameOk]   = useState(null);

  /* teamNames: { [lead.id]: "Current Name From DB" }
     Fetched fresh from WorkPulse_Teams on every mount.
     This is the ONLY source of truth  no derivation from
     React state, no sync races, no stale data on re-login. */
  const [teamNames,    setTeamNames]   = useState({});
  const [loadingTeams, setLoadingTeams] = useState(true);

  /* Derive live leads from real DB users, assign palette colours by index */
  const liveLeads = useMemo(
    () => users.filter(u => u.role === "lead").map((l, i) => ({ ...l, color: TEAM_COLORS[i % TEAM_COLORS.length] })),
    [users]
  );

  /* Seed teamNames from live users on first load, then keep in sync with renames */
  const seededRef = useRef(false);
  useEffect(() => {
    if (seededRef.current || liveLeads.length === 0) return;
    seededRef.current = true;
    setTeamNames(Object.fromEntries(liveLeads.map(l => [l.id, l.team])));
    setLoadingTeams(false);
    /* Background: persist leadname in WorkPulse_Teams so rename history survives */
    dbSeedTeamNames(liveLeads.map(l => ({ leadId: l.id, teamName: l.team })));
  }, [liveLeads.length]);

  const toggle = id => setExpanded(prev => ({ ...prev, [id]: !prev[id] }));

  /* Name: local override (post-rename)  DB user team field */
  const getTeamName = lead => teamNames[lead.id] || lead.team;

  const startEdit = (lead, e) => {
    e.stopPropagation();
    setEditingId(lead.id);
    setDraftName(getTeamName(lead));
    setRenameErr("");
  };

  const cancelEdit = e => {
    if (e) e.stopPropagation();
    setEditingId(null);
    setDraftName("");
    setRenameErr("");
  };

  const saveEdit = async (lead, e) => {
    if (e) e.stopPropagation();
    const oldName = getTeamName(lead);
    const newName = draftName.trim();
    if (!newName)            { setRenameErr("Name cannot be empty."); return; }
    if (newName === oldName) { cancelEdit(); return; }

    setRenameBusy(true);
    setRenameErr("");
    try {
      /* DB: updates WorkPulse_Users (Team field) + WorkPulse_Teams (persisted name) */
      await dbRenameTeam(oldName, newName, lead.id);

      /* Update local display instantly */
      setTeamNames(prev => ({ ...prev, [lead.id]: newName }));

      /* Keep users state in sync for Analytics / Employees pages.
         dbSyncUsers will NOT run for this because users isn't changed
         via setUsers  we're updating team display only via teamNames. */
      setUsers(prev => prev.map(u =>
        u.team === oldName ? { ...u, team: newName } : u
      ));

      setRenameOk(lead.id);
      setTimeout(() => setRenameOk(null), 2500);
      setEditingId(null);
      setDraftName("");
    } catch (err) {
      setRenameErr(err.message || "Rename failed. Try again.");
    } finally {
      setRenameBusy(false);
    }
  };

  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 14 }}>
      {loadingTeams && (
        <div style={{ textAlign: "center", padding: 16, color: C.muted, fontSize: 12, fontFamily: MONO }}>
          Loading teams
        </div>
      )}
      {liveLeads.map((lead, li) => {
        const teamName    = getTeamName(lead);
        const teamEmps    = users.filter(u => u.role === "employee" && u.leadId === lead.id);
        const todayReps   = reports ? reports.filter(r => r.leadId === lead.id && r.date === DEMO_TODAY) : [];
        const reportedIds = new Set(todayReps.map(r => r.userId));
        const reported    = teamEmps.filter(e => reportedIds.has(e.id)).length;
        const pct         = teamEmps.length ? Math.round((reported / teamEmps.length) * 100) : 0;
        const isOpen      = !!expanded[lead.id];
        const isEditing   = editingId === lead.id;
        const justSaved   = renameOk === lead.id;

        return (
          <div key={lead.id} style={{ background: C.card, border: `1px solid ${isOpen ? lead.color + "55" : C.border}`, borderRadius: 14, overflow: "hidden", transition: "border-color .2s" }}>
            <div style={{ height: 4, background: lead.color }} />

            <div
              onClick={() => !isEditing && toggle(lead.id)}
              style={{ padding: "16px 20px", cursor: isEditing ? "default" : "pointer", display: "flex", alignItems: "center", gap: 14, userSelect: "none" }}
            >
              {/* Lead avatar */}
              <div style={{ width: 44, height: 44, borderRadius: 12, background: `${lead.color}20`, border: `1px solid ${lead.color}40`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 14, fontWeight: 700, color: lead.color, flexShrink: 0 }}>
                {lead.avatar}
              </div>

              {/* Info / inline edit */}
              <div style={{ flex: 1, minWidth: 0 }}>
                {isEditing ? (
                  <div onClick={e => e.stopPropagation()} style={{ display: "flex", flexDirection: "column", gap: 4 }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                      <input
                        autoFocus
                        value={draftName}
                        onChange={e => { setDraftName(e.target.value); setRenameErr(""); }}
                        onKeyDown={e => { if (e.key === "Enter") saveEdit(lead, e); if (e.key === "Escape") cancelEdit(e); }}
                        style={{ flex: 1, padding: "5px 9px", borderRadius: 7, border: `1px solid ${renameErr ? C.red : C.accent}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 13, fontWeight: 700, fontFamily: SYNE, outline: "none", maxWidth: 220 }}
                      />
                      <button onClick={e => saveEdit(lead, e)} disabled={renameBusy}
                        style={{ padding: "5px 12px", borderRadius: 7, border: "none", background: C.accent, color: "#fff", fontSize: 11, fontWeight: 700, cursor: renameBusy ? "wait" : "pointer", opacity: renameBusy ? .7 : 1, fontFamily: MONO }}>
                        {renameBusy ? "" : "Save"}
                      </button>
                      <button onClick={cancelEdit}
                        style={{ padding: "5px 10px", borderRadius: 7, border: `1px solid ${C.border}`, background: "transparent", color: C.muted, fontSize: 11, fontWeight: 600, cursor: "pointer", fontFamily: MONO }}>
                        Cancel
                      </button>
                    </div>
                    {renameErr && (
                      <div style={{ fontSize: 10, color: C.red, fontFamily: MONO, lineHeight: 1.5, background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 6, padding: "6px 9px", marginTop: 2 }}>
                         {renameErr}
                      </div>
                    )}
                  </div>
                ) : (
                  <div style={{ display: "flex", alignItems: "center", gap: 7 }}>
                    <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A" }}>
                      {teamName} Team
                    </div>
                    {justSaved && (
                      <span style={{ fontSize: 10, color: C.green, fontFamily: MONO, background: `${C.green}15`, padding: "2px 7px", borderRadius: 6 }}> Saved</span>
                    )}
                    {role === "admin" && (
                      <button onClick={e => startEdit(lead, e)} title="Rename team"
                        style={{ background: "transparent", border: `1px solid ${C.border}`, borderRadius: 6, padding: "2px 7px", cursor: "pointer", fontSize: 11, color: C.muted, lineHeight: 1, display: "flex", alignItems: "center", gap: 3, transition: "all .15s" }}
                        onMouseEnter={e => { e.currentTarget.style.borderColor = C.accent; e.currentTarget.style.color = C.accent; }}
                        onMouseLeave={e => { e.currentTarget.style.borderColor = C.border; e.currentTarget.style.color = C.muted; }}>
                         <span style={{ fontFamily: MONO, fontSize: 10 }}>Rename</span>
                      </button>
                    )}
                  </div>
                )}
                {!isEditing && (
                  <div style={{ fontSize: 11, color: C.muted, marginTop: 1 }}>Lead: {lead.name}  {teamEmps.length} members</div>
                )}
              </div>

              {/* Mini avatar chips */}
              {!isEditing && (
                <div style={{ display: "flex", gap: 4 }}>
                  {teamEmps.slice(0, 5).map(e => (
                    <div key={e.id} title={e.name}
                      style={{ width: 26, height: 26, borderRadius: 7, background: `${lead.color}20`, border: `1px solid ${lead.color}40`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 8, fontWeight: 700, color: lead.color, opacity: reportedIds.has(e.id) ? 1 : .45 }}>
                      {e.avatar}
                    </div>
                  ))}
                  {teamEmps.length > 5 && (
                    <div style={{ width: 26, height: 26, borderRadius: 7, background: C.border, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 8, color: C.muted, fontFamily: MONO }}>
                      +{teamEmps.length - 5}
                    </div>
                  )}
                </div>
              )}

              {/* Progress bar + chevron */}
              {!isEditing && (
                <div style={{ display: "flex", flexDirection: "column", alignItems: "flex-end", gap: 4, flexShrink: 0, minWidth: 80 }}>
                  <span style={{ fontSize: 10, color: pct === 100 ? C.green : C.amber, fontFamily: MONO }}>{reported}/{teamEmps.length} today</span>
                  <div style={{ width: 80, height: 4, background: C.border, borderRadius: 2 }}>
                    <div style={{ height: "100%", width: `${pct}%`, background: `linear-gradient(90deg,${lead.color},${lead.color}99)`, borderRadius: 2, transition: "width .5s" }} />
                  </div>
                </div>
              )}
              {!isEditing && (
                <div style={{ fontSize: 16, color: C.muted, transition: "transform .25s", transform: isOpen ? "rotate(180deg)" : "rotate(0deg)", flexShrink: 0 }}>⌄</div>
              )}
            </div>

            {/* Expanded member list */}
            {isOpen && !isEditing && (
              <div style={{ borderTop: `1px solid ${C.border}`, padding: "14px 20px", display: "flex", flexDirection: "column", gap: 8, background: "#F5F1EC" }}>
                <div style={{ fontSize: 10, fontWeight: 600, color: C.muted, fontFamily: MONO, letterSpacing: ".06em", marginBottom: 4 }}>
                  TEAM MEMBERS  {teamEmps.length} total
                </div>
                {teamEmps.map((emp, i) => {
                  const hasReported = reportedIds.has(emp.id);
                  return (
                    <div key={emp.id} style={{ display: "flex", alignItems: "center", gap: 12, padding: "10px 14px", borderRadius: 10, border: `1px solid ${hasReported ? lead.color + "30" : C.border}`, background: hasReported ? `${lead.color}06` : "transparent", transition: "all .15s" }}>
                      <Avatar initials={emp.avatar} index={li * 4 + i} size={34} radius={9} />
                      <div style={{ flex: 1, minWidth: 0 }}>
                        <div style={{ fontSize: 13, fontWeight: 600, color: "#0A0A0A" }}>{emp.name}</div>
                        <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{emp.pos}  {emp.email}</div>
                      </div>
                      <div style={{ display: "flex", alignItems: "center", gap: 8, flexShrink: 0 }}>
                        <span style={{ fontSize: 10, padding: "2px 8px", borderRadius: 10, background: emp.status === "active" ? `${C.green}15` : `${C.red}15`, color: emp.status === "active" ? C.green : C.red, border: `1px solid ${emp.status === "active" ? C.green : C.red}25`, fontFamily: MONO }}>
                          {emp.status}
                        </span>
                        <span style={{ fontSize: 14 }} title={hasReported ? "Reported today" : "Not yet reported"}>
                          {hasReported ? "✅" : "⚠️"}
                        </span>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
}
function EmployeesPage({ user, role, users, setUsers, setPage }) {
  /* Show only real DB users  no dummy data */
  const myTeam = role === "lead"
    ? users.filter(u => u.role === "employee" && u.leadId === user.id)
    : users.filter(u => u.role === "employee");
  const [selectedEmp, setSelectedEmp] = useState(null);

  return (
    <div style={{ padding: 24 }}>
      <EmpTable
        employees={myTeam}
        leads={users.filter(u => u.role === "lead").map((l, i) => ({ ...l, color: TEAM_COLORS[i % TEAM_COLORS.length] }))}
        showLead={role === "admin"}
        onClickEmployee={setSelectedEmp}
      />
      {selectedEmp && (
        <EmployeeProfileModal
          emp={selectedEmp}
          users={users}
          setUsers={setUsers}
          role={role}
          setPage={setPage}
          onClose={() => setSelectedEmp(null)}
        />
      )}
    </div>
  );
}

/*  EMPLOYEE PROFILE MODAL  */
function EmployeeProfileModal({ emp, users, setUsers, role, setPage, onClose }) {
  const [showPromote, setShowPromote] = useState(false);

  /* Find full user record for join date */
  const userRecord = users.find(u => u.id === emp.id) || {};
  const joinedDate = userRecord.createdAt ? fmtDate(userRecord.createdAt.slice(0, 10)) : "";

  /* Find team lead name */
  const leadUser = users.find(u => u.id === emp.leadId || u.id === emp.lead) || {};
  const leadName = leadUser.name || "";

  const ovl = { position: "fixed", inset: 0, background: "rgba(0,0,0,.78)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 16, animation: "wpFadeIn .2s ease", backdropFilter: "blur(2px)" };

  if (showPromote) {
    return (
      <PromoteLeadModal
        emp={emp}
        users={users}
        setUsers={setUsers}
        setPage={setPage}
        onClose={() => { setShowPromote(false); onClose(); }}
        onBack={() => setShowPromote(false)}
      />
    );
  }

  return (
    <div style={ovl} onClick={e => { if (e.target === e.currentTarget) onClose(); }}>
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 16, width: "100%", maxWidth: 440, overflow: "hidden", boxShadow: "0 24px 64px rgba(0,0,0,.6)", animation: "wpPop .32s cubic-bezier(.34,1.56,.64,1)" }}>
        {/* Header gradient bar */}
        <div style={{ height: 90, background: "linear-gradient(135deg,#3B82F6 0%,#6366F1 60%,#EC4899 100%)", position: "relative" }}>
          <button onClick={onClose} style={{ position: "absolute", top: 12, right: 12, background: "rgba(0,0,0,.35)", border: "none", color: "#fff", borderRadius: 7, width: 28, height: 28, fontSize: 15, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}>×</button>
          <div style={{ position: "absolute", bottom: -30, left: 24, width: 60, height: 60, borderRadius: 14, background: GRAD_EMP, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, fontWeight: 800, color: "#fff", border: `3px solid ${C.card}` }}>
            {emp.avatar || getInitials(emp.name)}
          </div>
        </div>

        {/* Body */}
        <div style={{ padding: "40px 24px 24px" }}>
          <div style={{ fontFamily: SYNE, fontSize: 19, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>{emp.name}</div>
          <div style={{ fontSize: 11, color: C.muted, fontFamily: MONO, marginBottom: 18 }}>{emp.pos || "Employee"}</div>

          <div style={{ display: "flex", flexDirection: "column", gap: 9, marginBottom: 20 }}>
            {[
              [" Email", emp.email],
              [" Team", emp.team],
              [" Team Lead", leadName],
              [" Joined", joinedDate],
              [" Status", emp.status || "active"],
            ].map(([label, value]) => (
              <div key={label} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "9px 13px", background: "#F5F1EC", borderRadius: 9, border: `1px solid ${C.border}` }}>
                <span style={{ fontSize: 11, color: C.muted, fontFamily: MONO }}>{label}</span>
                <span style={{ fontSize: 12, fontWeight: 600, color: "#0A0A0A" }}>{value}</span>
              </div>
            ))}
          </div>

          {/* Promote button  admin only */}
          {role === "admin" && (
            <button
              onClick={() => setShowPromote(true)}
              style={{ width: "100%", padding: "11px", borderRadius: 9, border: "none", background: "linear-gradient(135deg,#F59E0B,#EF4444)", color: "#fff", fontSize: 13, fontWeight: 700, fontFamily: SYNE, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", gap: 8 }}
              onMouseEnter={e => e.currentTarget.style.opacity = ".88"}
              onMouseLeave={e => e.currentTarget.style.opacity = "1"}
            >
               Promote as New Lead
            </button>
          )}
        </div>
      </div>
    </div>
  );
}

/*  PROMOTE LEAD MODAL  */
function PromoteLeadModal({ emp, users, setUsers, setPage, onClose, onBack }) {
  const [mode, setMode]   = useState(null);       // "existing" | "new"
  const [selLead, setSelLead] = useState("");
  const [done, setDone]   = useState(false);
  const [err,  setErr]    = useState("");

  const allLeads = users.filter(u => u.role === "lead");
  const ovl = { position: "fixed", inset: 0, background: "rgba(0,0,0,.82)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1100, padding: 16, animation: "wpFadeIn .2s ease", backdropFilter: "blur(2px)" };
  const inp = { width: "100%", padding: "9px 12px", borderRadius: 8, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none", boxSizing: "border-box" };

  const handlePromote = () => {
    if (!selLead) { setErr("Please select a team lead to replace."); return; }
    const targetLead = users.find(u => u.id === selLead);
    if (!targetLead) { setErr("Lead not found."); return; }

    setUsers(prev => prev.map(u => {
      // Promoted employee  becomes lead, adopts the team
      if (u.id === emp.id) return { ...u, role: "lead", leadId: emp.id, team: targetLead.team, pos: `${targetLead.team} Lead`, empId: undefined };
      // Old lead  demoted to employee
      if (u.id === targetLead.id) return { ...u, role: "employee", empId: targetLead.id };
      // Team members of old lead  now report to promoted employee
      if (u.leadId === targetLead.id) return { ...u, leadId: emp.id, team: targetLead.team };
      return u;
    }));

    setDone(true);
    setTimeout(() => onClose(), 1600);
  };

  const handleNewTeam = () => {
    setPage("createuser");
    onClose();
  };

  return (
    <div style={ovl} onClick={e => { if (e.target === e.currentTarget) onBack(); }}>
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 16, width: "100%", maxWidth: 460, overflow: "hidden", boxShadow: "0 24px 64px rgba(0,0,0,.65)" }}>
        {/* Header */}
        <div style={{ padding: "14px 20px", borderBottom: `1px solid ${C.border}`, background: "linear-gradient(135deg,rgba(245,158,11,.12),rgba(239,68,68,.08))", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
          <div>
            <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A" }}> Promote as New Lead</div>
            <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginTop: 2 }}>Promoting: {emp.name}</div>
          </div>
          <button onClick={onBack} style={{ background: "transparent", border: "none", color: C.muted, fontSize: 17, cursor: "pointer", padding: 4 }}>←</button>
        </div>

        <div style={{ padding: 20, display: "flex", flexDirection: "column", gap: 16 }}>
          {/* Mode selector */}
          {!done && (
            <div>
              <div style={{ fontSize: 9, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 8 }}>ASSIGN TO WHICH TEAM?</div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 9 }}>
                {[["existing","","Existing Team","Replace a current lead"],["new","","New Team","Create a brand-new team"]].map(([k, ic, ti, de]) => (
                  <button key={k} onClick={() => { setMode(k); setErr(""); }}
                    style={{ padding: "12px", borderRadius: 10, border: `1px solid ${mode === k ? C.amber : C.border}`, background: mode === k ? "rgba(245,158,11,.1)" : "transparent", color: mode === k ? C.amber : C.muted, textAlign: "left", cursor: "pointer", transition: "all .15s" }}>
                    <div style={{ fontSize: 18, marginBottom: 5 }}>{ic}</div>
                    <div style={{ fontSize: 12, fontWeight: 700, fontFamily: SYNE, color: mode === k ? "#0A0A0A" : C.dim, marginBottom: 3 }}>{ti}</div>
                    <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{de}</div>
                  </button>
                ))}
              </div>
            </div>
          )}

          {/* Existing team  lead dropdown */}
          {mode === "existing" && !done && (
            <div>
              <div style={{ fontSize: 9, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 6 }}>SELECT LEAD TO REPLACE *</div>
              <select value={selLead} onChange={e => { setSelLead(e.target.value); setErr(""); }} style={inp}>
                <option value="">Choose a lead...</option>
                {allLeads.map(l => (
                  <option key={l.id} value={l.id}>{l.name}  {l.team} Team</option>
                ))}
              </select>
              {selLead && (
                <div style={{ marginTop: 8, padding: "9px 12px", background: "rgba(239,68,68,.07)", border: `1px solid ${C.red}30`, borderRadius: 8, fontSize: 11, color: C.muted, lineHeight: 1.5 }}>
                   <strong style={{ color: "#0A0A0A" }}>{users.find(u => u.id === selLead)?.name}</strong> will be demoted to Employee.<br />
                  <strong style={{ color: "#0A0A0A" }}>{emp.name}</strong> will become the new {users.find(u => u.id === selLead)?.team} Lead.
                </div>
              )}
              {err && <div style={{ marginTop: 6, background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red }}> {err}</div>}
            </div>
          )}

          {/* New team  redirect info */}
          {mode === "new" && !done && (
            <div style={{ padding: "12px 14px", background: "rgba(59,130,246,.07)", border: `1px solid ${C.accent}25`, borderRadius: 9, fontSize: 12, color: C.dim, lineHeight: 1.6 }}>
               You'll be taken to <strong style={{ color: C.accent }}>Create User/Team  New Team</strong> where you can name the new team and assign members to <strong style={{ color: "#0A0A0A" }}>{emp.name}</strong>.
            </div>
          )}

          {/* Success */}
          {done && (
            <div style={{ padding: "16px", textAlign: "center", background: `${C.green}10`, border: `1px solid ${C.green}30`, borderRadius: 10 }}>
              <div style={{ fontSize: 28, marginBottom: 8 }}>✅</div>
              <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: C.green }}>Promoted Successfully!</div>
              <div style={{ fontSize: 11, color: C.muted, marginTop: 4 }}>{emp.name} is now a Team Lead.</div>
            </div>
          )}

          {/* Actions */}
          {!done && (
            <div style={{ display: "flex", gap: 9 }}>
              <button onClick={onBack} style={{ flex: 1, padding: "10px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer" }}> Back</button>
              {mode === "existing" && (
                <button onClick={handlePromote} style={{ flex: 2, padding: "10px", borderRadius: 8, border: "none", background: "linear-gradient(135deg,#F59E0B,#EF4444)", color: "#fff", fontSize: 12, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>
                   Confirm Promotion
                </button>
              )}
              {mode === "new" && (
                <button onClick={handleNewTeam} style={{ flex: 2, padding: "10px", borderRadius: 8, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 12, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>
                   Go to Create Team
                </button>
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
function EditUserModal({ editedUser, users, setUsers, isAdmin, currentUser, onClose }) {
  const [form, setForm] = useState({ name: editedUser.name, email: editedUser.email, password: "", team: editedUser.team || "", pos: editedUser.pos || "", status: editedUser.status || "active" });
  const [done, setDone] = useState(false); const [err, setErr] = useState("");
  const [showPw, setShowPw] = useState(false);

  /*  Promote section  */
  const [showPromote, setShowPromote] = useState(false);
  const [promoteTarget, setPromoteTarget] = useState(null);
  const [teamChoice, setTeamChoice]     = useState(null);
  const [existingTeamSel, setExistingTeamSel] = useState("");
  const [newTeamName, setNewTeamName]   = useState("");
  const [selMembers, setSelMembers]     = useState(new Set());
  const [promoteDone, setPromoteDone]   = useState(false);
  const [promoteErr, setPromoteErr]     = useState("");

  const inp = { width: "100%", padding: "9px 12px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none", boxSizing: "border-box" };
  const chipBtn = (active, color) => ({ padding: "8px 14px", borderRadius: 8, border: `1px solid ${active ? color : C.border}`, background: active ? `${color}18` : "transparent", color: active ? color : C.dim, fontSize: 11, fontWeight: active ? 700 : 500, cursor: "pointer", transition: "all .15s" });
  const editEmailDupe = form.email.trim() &&
    users.some(u => u.email.toLowerCase() === form.email.trim().toLowerCase() && u.id !== editedUser.id);

  const userRole = editedUser.role;
  const isOriginalAdmin = currentUser?.id === "admin1";
  const allEmps  = users.filter(u => u.role === "employee" && u.id !== editedUser.id);
  const existingTeams = [...new Set(users.filter(u => u.role === "lead").map(u => u.team).filter(Boolean))];
  const crossTeam = [...selMembers].map(id => users.find(u => u.id === id)).filter(m => m && m.team && m.team !== newTeamName.trim());
  const toggleMember = id => setSelMembers(prev => { const n = new Set(prev); n.has(id) ? n.delete(id) : n.add(id); return n; });

  /* Resolve which lead owns the currently-selected team.
     "All Teams" is treated as "no team / no lead" — resets both fields. */
  const isNoTeam    = !form.team || form.team === "All Teams";
  const resolvedLead = isNoTeam ? null : (users.find(u => u.role === "lead" && u.team === form.team) || null);
  const teamChanged  = form.team !== (editedUser.team || "");

  /*  Save basic edits  */
  const save = async () => {
    if (!form.name.trim() || !form.email.trim()) { setErr("Name and email are required"); return; }
    if (!isValidCorpEmail(form.email)) { setErr(DOMAIN_ERR); return; }
    if (users.some(u => u.email.toLowerCase() === form.email.trim().toLowerCase() && u.id !== editedUser.id)) {
      setErr("This email is already registered to another account"); return;
    }
    if (form.password && form.password.trim().length > 0) {
      if (form.password.trim().length < PW_MIN) { setErr(PW_ERR_LEN); return; }
      if (!PW_REGEX.test(form.password.trim())) { setErr(PW_ERR_CHR); return; }
      await dbUpdatePassword(editedUser.id, form.password.trim()).catch(console.warn);
    }
    /* If email or name changed, use the dedicated profile endpoint (plain UPDATE) */
    const emailChanged = form.email.trim().toLowerCase() !== editedUser.email.toLowerCase();
    const nameChanged  = form.name.trim() !== editedUser.name;
    if (emailChanged || nameChanged) {
      try {
        await dbUpdateProfile(editedUser.id, {
          name:   form.name.trim(),
          email:  form.email.trim().toLowerCase(),
          pos:    form.pos || editedUser.pos || "",
          avatar: getInitials(form.name.trim()),
        });
      } catch (err) {
        setErr(err.message || "Failed to update email. It may already be in use.");
        return;
      }
    }
    /* Auto-assign leadId based on the selected team's lead.
       "All Teams" or empty team → clear leadId entirely. */
    const newLeadId  = isNoTeam ? "" : (resolvedLead ? resolvedLead.id : "");
    const savedTeam  = isNoTeam ? "All Teams" : form.team;
    const { password: _pw, ...safeForm } = form;
    setUsers(prev => prev.map(u =>
      u.id === editedUser.id
        ? { ...u, ...safeForm, team: savedTeam, email: form.email.trim().toLowerCase(), name: form.name.trim(), leadId: newLeadId }
        : u
    ));
    setDone(true); setTimeout(() => onClose(), 900);
  };

  /*  Execute promotion / demotion  */
  const doPromote = () => {
    setPromoteErr("");
    if (promoteTarget === "admin") {
      setUsers(prev => prev.map(u => u.id === editedUser.id ? { ...u, role: "admin", pos: u.pos || "Admin" } : u));
      setPromoteDone(true); setTimeout(() => onClose(), 1200); return;
    }
    if (promoteTarget === "employee") {
      setUsers(prev => prev.map(u => u.id === editedUser.id ? { ...u, role: "employee", pos: u.pos } : u));
      setPromoteDone(true); setTimeout(() => onClose(), 1200); return;
    }
    if (promoteTarget === "lead") {
      if (!teamChoice) { setPromoteErr("Choose Existing Team or New Team"); return; }
      if (teamChoice === "existing") {
        if (!existingTeamSel) { setPromoteErr("Select a team"); return; }
        const leadOfTeam = users.find(u => u.role === "lead" && u.team === existingTeamSel);
        const newLeadId  = editedUser.id;
        setUsers(prev => prev.map(u => {
          if (u.id === editedUser.id) return { ...u, role: "lead", team: existingTeamSel, leadId: newLeadId, pos: u.pos || `${existingTeamSel} Lead` };
          if (leadOfTeam && u.role === "employee" && u.leadId === leadOfTeam.leadId) return { ...u, leadId: newLeadId };
          return u;
        }));
        setPromoteDone(true); setTimeout(() => onClose(), 1200); return;
      }
      if (teamChoice === "new") {
        if (!newTeamName.trim()) { setPromoteErr("Enter a team name"); return; }
        const newLeadId = editedUser.id;
        setUsers(prev => prev.map(u => {
          if (u.id === editedUser.id) return { ...u, role: "lead", team: newTeamName.trim(), leadId: newLeadId, pos: u.pos || `${newTeamName.trim()} Lead` };
          if (selMembers.has(u.id))  return { ...u, team: newTeamName.trim(), leadId: newLeadId };
          return u;
        }));
        setPromoteDone(true); setTimeout(() => onClose(), 1200); return;
      }
    }
  };

  const isActive = form.status === "active";

  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.45)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 16, animation: "wpFadeIn .2s ease", backdropFilter: "blur(2px)" }} onClick={e => { if (e.target === e.currentTarget) onClose(); }}>
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, width: "100%", maxWidth: 480, maxHeight: "92vh", display: "flex", flexDirection: "column", overflow: "hidden", boxShadow: "0 24px 64px rgba(0,0,0,.5)", animation: "wpPop .32s cubic-bezier(.34,1.56,.64,1)" }}>

        {/* Header */}
        <div style={{ padding: "14px 20px", borderBottom: `1px solid ${C.border}`, background: "linear-gradient(135deg,rgba(59,130,246,.08),rgba(99,102,241,.05))", display: "flex", alignItems: "center", justifyContent: "space-between", flexShrink: 0 }}>
          <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A" }}> Edit Account  {editedUser.name}</div>
          <button onClick={onClose} style={{ background: "transparent", border: "none", color: C.muted, fontSize: 17, cursor: "pointer", padding: 4 }}>×</button>
        </div>

        {/* Scrollable body */}
        <div style={{ padding: 20, display: "flex", flexDirection: "column", gap: 12, overflowY: "auto" }}>

          {/* Basic fields */}
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
            <div><div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 4 }}>FULL NAME *</div><input type="text" value={form.name} onChange={e => setForm(f => ({ ...f, name: e.target.value }))} style={inp} /></div>
            <div>
              <div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 4 }}>EMAIL *</div>
              <input
                type="email"
                value={form.email}
                autoComplete="off"
                onChange={e => setForm(f => ({ ...f, email: e.target.value }))}
                style={{ ...inp, borderColor: editEmailDupe ? C.red : C.border, background: editEmailDupe ? `${C.red}08` : inp.background }}
              />
              {editEmailDupe && (
                <div style={{ marginTop: 4, fontSize: 10, color: C.red, fontFamily: MONO }}>
                   Already registered to another account
                </div>
              )}
            </div>
          </div>

          {/* Password */}
          <div>
            <div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 4 }}>
              SET NEW PASSWORD <span style={{ color: C.muted }}>(leave blank to keep current)</span>
            </div>
            <div style={{ position: "relative" }}>
              <input
                type={showPw ? "text" : "password"}
                autoComplete="new-password"
                placeholder="Type new password to change it"
                value={form.password}
                onChange={e => setForm(f => ({ ...f, password: e.target.value }))}
                style={{ ...inp, paddingRight: 38 }}
              />
              <button onClick={() => setShowPw(p => !p)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "transparent", border: "none", color: C.muted, cursor: "pointer", fontSize: 15, padding: 2, lineHeight: 1 }}>
                {showPw ? <EyeOffIcon /> : <EyeIcon />}
              </button>
            </div>
            <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginTop: 4 }}>
               Only the new password you type here is visible  the existing password is never accessible.
            </div>
          </div>

          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
            <div>
              <div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 4 }}>TEAM</div>
              {isAdmin ? (
                <div>
                  <select value={form.team} onChange={e => setForm(f => ({ ...f, team: e.target.value }))} style={inp}>
                    <option value="All Teams">All Teams (no lead)</option>
                    {[...new Set(users.filter(u => u.role === "lead").map(u => u.team).filter(Boolean))].sort().map(t => <option key={t} value={t}>{t}</option>)}
                  </select>
                  {/* Lead assignment preview */}
                  <div style={{ marginTop: 5, fontSize: 10, fontFamily: MONO, color: resolvedLead ? C.green : C.muted }}>
                    {resolvedLead ? `↳ Will be assigned to: ${resolvedLead.name}` : "↳ No lead assigned"}
                  </div>
                </div>
              ) : <div style={{ ...inp, color: C.dim, display: "flex", alignItems: "center" }}>{form.team}</div>}
            </div>
            <div><div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 4 }}>POSITION</div><input type="text" value={form.pos} onChange={e => setForm(f => ({ ...f, pos: e.target.value }))} style={inp} /></div>
          </div>

          {/* Status toggle */}
          <div>
            <div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 8 }}>STATUS</div>
            <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
              <div onClick={() => setForm(f => ({ ...f, status: isActive ? "inactive" : "active" }))}
                style={{ width: 48, height: 26, borderRadius: 13, background: isActive ? C.green : "#1E2A40", position: "relative", cursor: "pointer", transition: "background .22s", border: `1px solid ${isActive ? C.green : C.border}`, flexShrink: 0 }}>
                <div style={{ position: "absolute", top: 3, left: isActive ? 24 : 3, width: 18, height: 18, borderRadius: "50%", background: "#fff", transition: "left .22s", boxShadow: "0 1px 4px rgba(0,0,0,.35)" }} />
              </div>
              <span style={{ fontSize: 12, fontWeight: 600, color: isActive ? C.green : C.red, fontFamily: MONO }}>{isActive ? " Active" : " Inactive"}</span>
            </div>
          </div>

          {err && <div style={{ background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red }}> {err}</div>}

          {/* Save row */}
          <div style={{ display: "flex", gap: 9 }}>
            <button onClick={onClose} style={{ flex: 1, padding: "10px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>Cancel</button>
            <button onClick={save} disabled={done} style={{ flex: 2, padding: "10px", borderRadius: 8, border: "none", background: done ? C.green : GRAD_ACC, color: "#fff", fontSize: 12, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>
              {done ? " Saved!" : " Save Changes"}
            </button>
          </div>

          {/*  Promote / Demote section 
              Visible to any admin for non-admin users (promote/change role).
              Visible ONLY to Admin1 when editing another admin (demote).  */}
          {isAdmin && (userRole !== "admin" || (isOriginalAdmin && editedUser.id !== currentUser?.id)) && (
            <>
              <div style={{ display: "flex", alignItems: "center", gap: 8, margin: "4px 0" }}>
                <div style={{ flex: 1, height: 1, background: C.border }} />
                <button onClick={() => { setShowPromote(p => !p); setPromoteTarget(null); setTeamChoice(null); setPromoteErr(""); setPromoteDone(false); }}
                  style={{ padding: "5px 14px", borderRadius: 20, border: `1px solid ${showPromote ? C.amber + "80" : C.border}`, background: showPromote ? `${C.amber}12` : "transparent", color: showPromote ? C.amber : C.muted, fontSize: 10, fontWeight: 700, cursor: "pointer", fontFamily: MONO, letterSpacing: ".04em", display: "flex", alignItems: "center", gap: 5, whiteSpace: "nowrap" }}>
                   {showPromote ? "Hide" : (userRole === "admin" ? "Demote Admin" : "Promote / Change Role")}
                </button>
                <div style={{ flex: 1, height: 1, background: C.border }} />
              </div>

              {showPromote && (
                <div style={{ background: "#F0EBE3", border: `1px solid ${C.amber}25`, borderRadius: 12, padding: 16, display: "flex", flexDirection: "column", gap: 14 }}>

                  {promoteDone ? (
                    <div style={{ textAlign: "center", padding: "10px 0" }}>
                      <div style={{ fontSize: 32, marginBottom: 8 }}>✅</div>
                      <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: C.green }}>Role Updated Successfully!</div>
                      <div style={{ fontSize: 11, color: C.muted, marginTop: 4 }}>Closing</div>
                    </div>
                  ) : (
                    <>
                      {/*  Role chips  */}
                      <div>
                        <div style={{ fontSize: 9, fontWeight: 700, color: C.dim, fontFamily: MONO, letterSpacing: ".07em", marginBottom: 8 }}>SELECT NEW ROLE</div>
                        <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>

                          {/* Employee  promote to lead or admin */}
                          {userRole === "employee" && (
                            <>
                              <button onClick={() => { setPromoteTarget("lead"); setTeamChoice(null); setPromoteErr(""); }} style={chipBtn(promoteTarget === "lead", C.accent)}> Promote to Lead</button>
                              <button onClick={() => { setPromoteTarget("admin"); setTeamChoice(null); setPromoteErr(""); }} style={chipBtn(promoteTarget === "admin", C.amber)}> Promote to Admin</button>
                            </>
                          )}

                          {/* Lead  promote to admin or demote to employee */}
                          {userRole === "lead" && (
                            <>
                              <button onClick={() => { setPromoteTarget("admin"); setTeamChoice(null); setPromoteErr(""); }} style={chipBtn(promoteTarget === "admin", C.amber)}> Promote to Admin</button>
                              <button onClick={() => { setPromoteTarget("employee"); setTeamChoice(null); setPromoteErr(""); }} style={chipBtn(promoteTarget === "employee", C.red)}> Demote to Employee</button>
                            </>
                          )}

                          {/* Admin  demote to lead or employee (Admin1 only) */}
                          {userRole === "admin" && (
                            <>
                              <button onClick={() => { setPromoteTarget("lead"); setTeamChoice(null); setPromoteErr(""); }} style={chipBtn(promoteTarget === "lead", C.accent)}> Demote to Lead</button>
                              <button onClick={() => { setPromoteTarget("employee"); setTeamChoice(null); setPromoteErr(""); }} style={chipBtn(promoteTarget === "employee", C.red)}> Demote to Employee</button>
                            </>
                          )}

                        </div>
                      </div>

                      {/*  Team selection (when target role is lead)  */}
                      {promoteTarget === "lead" && (
                        <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                          <div>
                            <div style={{ fontSize: 9, fontWeight: 700, color: C.dim, fontFamily: MONO, letterSpacing: ".07em", marginBottom: 8 }}>ASSIGN TEAM</div>
                            <div style={{ display: "flex", gap: 8 }}>
                              <button onClick={() => { setTeamChoice("existing"); setNewTeamName(""); setSelMembers(new Set()); }} style={chipBtn(teamChoice === "existing", C.cyan)}> Existing Team</button>
                              <button onClick={() => { setTeamChoice("new"); setExistingTeamSel(""); }}                          style={chipBtn(teamChoice === "new", C.pink)}> New Team</button>
                            </div>
                          </div>

                          {teamChoice === "existing" && (
                            <div>
                              <div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 6 }}>SELECT TEAM</div>
                              {existingTeams.length === 0
                                ? <div style={{ fontSize: 11, color: C.muted, fontFamily: MONO }}>No existing teams found.</div>
                                : <select value={existingTeamSel} onChange={e => setExistingTeamSel(e.target.value)} style={{ ...inp, background: "#FAF7F4" }}>
                                    <option value=""> Choose a team </option>
                                    {existingTeams.map(t => <option key={t} value={t}>{t}</option>)}
                                  </select>
                              }
                            </div>
                          )}

                          {teamChoice === "new" && (
                            <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                              <div>
                                <div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 5 }}>TEAM NAME</div>
                                <input type="text" placeholder="e.g. Product, Growth" value={newTeamName} onChange={e => setNewTeamName(e.target.value)} style={inp} />
                              </div>
                              <div>
                                <div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 5 }}>
                                  ADD TEAM MEMBERS <span style={{ color: C.muted, fontWeight: 400, marginLeft: 6 }}>{selMembers.size} selected</span>
                                </div>
                                <div style={{ border: `1px solid ${C.border}`, borderRadius: 9, overflow: "hidden", maxHeight: 190, overflowY: "auto" }}>
                                  {allEmps.length === 0
                                    ? <div style={{ padding: 14, fontSize: 11, color: C.muted, textAlign: "center" }}>No other employees found</div>
                                    : allEmps.map((emp, i) => {
                                        const checked = selMembers.has(emp.id);
                                        const diffTeam = emp.team && emp.team !== newTeamName.trim() && newTeamName.trim();
                                        return (
                                          <div key={emp.id} onClick={() => toggleMember(emp.id)}
                                            style={{ display: "flex", alignItems: "center", gap: 10, padding: "9px 12px", cursor: "pointer", background: checked ? `${C.accent}10` : i % 2 === 0 ? "#F0EBE3" : "#F5F1EC", borderBottom: i < allEmps.length - 1 ? `1px solid ${C.border}` : "none", transition: "background .12s" }}>
                                            <div style={{ width: 16, height: 16, borderRadius: 4, border: `2px solid ${checked ? C.accent : C.border}`, background: checked ? C.accent : "transparent", flexShrink: 0, display: "flex", alignItems: "center", justifyContent: "center", transition: "all .12s" }}>
                                              {checked && <span style={{ color: "#fff", fontSize: 10, fontWeight: 900, lineHeight: 1 }}></span>}
                                            </div>
                                            <div style={{ flex: 1, minWidth: 0 }}>
                                              <div style={{ fontSize: 12, fontWeight: checked ? 700 : 500, color: checked ? C.text : C.dim }}>{emp.name}</div>
                                              <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{emp.team || ""}  {emp.pos || emp.role}</div>
                                            </div>
                                            {diffTeam && checked && (
                                              <span style={{ fontSize: 9, padding: "2px 6px", borderRadius: 4, background: `${C.amber}18`, color: C.amber, border: `1px solid ${C.amber}30`, fontFamily: MONO, flexShrink: 0 }}>Team change</span>
                                            )}
                                          </div>
                                        );
                                      })
                                  }
                                </div>
                              </div>
                              {crossTeam.length > 0 && newTeamName.trim() && (
                                <div style={{ background: `${C.amber}0D`, border: `1px solid ${C.amber}35`, borderRadius: 8, padding: "10px 13px", fontSize: 11, color: C.amber, lineHeight: 1.6 }}>
                                   <strong>{crossTeam.length} member{crossTeam.length > 1 ? "s" : ""}</strong> ({crossTeam.map(m => m.name).join(", ")}) will be moved from their current team to <strong>"{newTeamName.trim()}"</strong>.
                                </div>
                              )}
                            </div>
                          )}
                        </div>
                      )}

                      {/*  Confirmation banner (admin promote or employee demote)  */}
                      {(promoteTarget === "admin" || promoteTarget === "employee") && (
                        <div style={{ background: promoteTarget === "admin" ? `${C.amber}0D` : `${C.red}0D`, border: `1px solid ${promoteTarget === "admin" ? C.amber : C.red}30`, borderRadius: 8, padding: "10px 13px", fontSize: 11, color: promoteTarget === "admin" ? C.amber : C.red, lineHeight: 1.6 }}>
                          {promoteTarget === "admin"
                            ? ` ${editedUser.name} will be granted Admin access across the entire portal.`
                            : ` ${editedUser.name} will be demoted to Employee. Their current team members won't be affected.`}
                        </div>
                      )}

                      {promoteErr && <div style={{ background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red }}> {promoteErr}</div>}

                      {/*  Confirm button  */}
                      {promoteTarget && (
                        <button onClick={doPromote}
                          style={{ padding: "10px 18px", borderRadius: 8, border: "none", background: promoteTarget === "admin" ? `linear-gradient(135deg,${C.amber},#EF4444)` : promoteTarget === "employee" ? C.red : GRAD_ACC, color: "#fff", fontSize: 12, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>
                          {promoteTarget === "lead"
                            ? (userRole === "admin" ? " Confirm Demote to Lead" : " Confirm Promote to Lead")
                            : promoteTarget === "admin"
                            ? " Confirm Promote to Admin"
                            : " Confirm Demote to Employee"}
                        </button>
                      )}
                    </>
                  )}
                </div>
              )}
            </>
          )}
        </div>
      </div>
    </div>
  );
}

/*  CREATE USER PAGE  */
function CreateUserPage({ role, user, users, setUsers, setPage }) {
  const isAdmin = role === "admin";
  const leads   = users.filter(u => u.role === "lead");
  const emps    = users.filter(u => u.role === "employee");
  const myLead  = users.find(u => u.id === user.id);
  /*  Dynamic team list: static defaults + any teams created at runtime  */
  /* Teams come exclusively from real DB users  no hardcoded fallbacks */
  const dynamicTeamOpts = [...new Set(users.map(u => u.team).filter(Boolean))].sort();

  /*  Tab state  */
  const [activeTab, setActiveTab] = useState("account");

  /*  New Account form  */
  /* assignedLead: for admins it's blank until they pick a lead from the dropdown.
     For leads, default to their own ID (user.leadId === user.id for leads).
     Fall back to user.id so a lead with a missing leadId field still creates
     employees that belong to their own team.                                    */
  const initForm = { name: "", email: "", password: "", newRole: "employee", team: isAdmin ? "" : (myLead?.team || ""), customTeam: "", pos: "", assignedLead: isAdmin ? "" : (user.leadId || user.id) };
  const [form, setForm] = useState(initForm);
  const [done, setDone] = useState(false);
  const [err,  setErr]  = useState("");
  const [showPw, setShowPw] = useState(false);

  /*  New Team form  */
  const initTeam = { teamName: "", leadId: "", memberIds: [] };
  const [teamForm, setTeamForm]   = useState(initTeam);
  const [teamDone, setTeamDone]   = useState(false);
  const [teamErr,  setTeamErr]    = useState("");

  const inp = { width: "100%", padding: "9px 12px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none", boxSizing: "border-box" };
  const lbl = { fontSize: 9, fontWeight: 600, color: C.dim, display: "block", marginBottom: 4, fontFamily: MONO, letterSpacing: ".05em" };
  const createEmailDupe = form.email.trim() &&
    users.some(u => u.email.toLowerCase() === form.email.trim().toLowerCase());

  /*  Account validation & submit  */
  const validate = () => {
    if (!form.name.trim()) return "Name is required";
    if (!form.email.trim() || !form.email.includes("@")) return "Valid email required";
    if (!isValidCorpEmail(form.email)) return DOMAIN_ERR;
    if (!form.password || form.password.length < PW_MIN) return PW_ERR_LEN;
    if (!PW_REGEX.test(form.password)) return PW_ERR_CHR;
    if (form.newRole === "lead" && !form.team) return "Team is required for a Lead";
    if (form.team === "__custom__" && !form.customTeam.trim()) return "Enter a custom team name";
    if (users.some(u => u.email.toLowerCase() === form.email.trim().toLowerCase())) return "Email already exists  this address is registered to another account";
    if (isAdmin  && form.newRole === "employee" && !form.assignedLead) return "Select a lead for this employee";
    if (!isAdmin && form.newRole === "employee" && !form.assignedLead) return "Lead ID not found for your account  please contact an administrator";
    return null;
  };
  const submit = async () => {
    const e = validate(); if (e) { setErr(e); return; } setErr("");
    const uid = `${form.newRole[0]}${Date.now()}`;
    const resolvedTeam = form.team === "__custom__" ? form.customTeam.trim() : form.team;
    const newUser = {
      id: uid,
      name: form.name.trim(),
      email: form.email.trim().toLowerCase(),
      password: form.password,
      role: form.newRole,
      team: isAdmin ? resolvedTeam : (myLead?.team || resolvedTeam),
      pos: form.pos || (form.newRole === "lead" ? `${resolvedTeam} Lead` : "Employee"),
      avatar: getInitials(form.name),
      status: "active",
      leadId: form.newRole === "lead" ? uid : (form.assignedLead || user.id),
      empId: form.newRole === "employee" ? uid : undefined,
      createdBy: user.id,
      createdAt: new Date().toISOString(),
    };
    try {
      await dbAddUser(newUser);
      /* Reload the full users list from DB after creation  never manually
         append to state. A manual append risks dbSyncUsers firing with a
         partial list (if the initial load was incomplete) which on the old
         server would trigger DELETE WHERE ID NOT IN (...) and wipe users.
         A full DB reload is always safe and keeps state consistent.        */
      const freshUsers = await dbLoadUsers();
      if (freshUsers.length > 0) setUsers(freshUsers);
      setDone(true); setTimeout(() => { setDone(false); setForm(initForm); }, 1600);
    } catch (ex) {
      setErr(ex.message || "Failed to create user");
    }
  };

  /*  New Team validation & submit  */
  const selectedLead = leads.find(l => l.id === teamForm.leadId);
  const validateTeam = () => {
    if (!teamForm.teamName.trim()) return "Team name is required";
    if (!teamForm.leadId) return "Please select a Lead";
    if (teamForm.memberIds.length === 0) return "Select at least one team member";
    return null;
  };
  const submitTeam = () => {
    const e = validateTeam(); if (e) { setTeamErr(e); return; } setTeamErr("");
    const newTeamName = teamForm.teamName.trim();
    setUsers(prev => prev.map(u => {
      if (u.id === teamForm.leadId) return { ...u, team: newTeamName };
      if (teamForm.memberIds.includes(u.id)) return { ...u, leadId: teamForm.leadId, team: newTeamName };
      return u;
    }));
    setTeamDone(true);
    setTimeout(() => { setTeamDone(false); setTeamForm(initTeam); }, 1800);
  };
  const toggleMember = id => setTeamForm(f => ({
    ...f,
    memberIds: f.memberIds.includes(id) ? f.memberIds.filter(x => x !== id) : [...f.memberIds, id]
  }));

  /*  Tab bar styles  */
  const tabStyle = active => ({
    flex: 1, padding: "10px 0", border: "none", borderBottom: `2px solid ${active ? C.accent : "transparent"}`,
    background: "transparent", color: active ? C.accent : C.muted, fontSize: 11, fontWeight: 700,
    fontFamily: MONO, cursor: "pointer", letterSpacing: ".04em", transition: "all .15s"
  });

  return (
    <div style={{ padding: 24, maxWidth: 620, margin: "0 auto" }}>
      {!isAdmin && (
        <div style={{ background: "rgba(59,130,246,.06)", border: `1px solid ${C.accent}20`, borderRadius: 10, padding: "11px 15px", marginBottom: 14, display: "flex", gap: 9 }}>
          <span></span>
          <div>
            <div style={{ fontSize: 11, fontWeight: 600, color: C.accent, marginBottom: 2 }}>Lead Access  Employee creation only</div>
            <div style={{ fontSize: 10, color: C.muted }}>New accounts are automatically assigned to your team ({myLead?.team || ""}).</div>
          </div>
        </div>
      )}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, overflow: "hidden" }}>
        {/* Header */}
        <div style={{ padding: "14px 20px", borderBottom: `1px solid ${C.border}`, background: "linear-gradient(135deg,rgba(59,130,246,.08),rgba(99,102,241,.05))" }}>
          <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A" }}>{isAdmin ? " Create New Account" : " Add Team Member"}</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{isAdmin ? "Create accounts or assemble a new team" : `Adding employee to ${myLead?.team} team`}</div>
        </div>

        {/*  Tab bar (admin only)  */}
        {isAdmin && (
          <div style={{ display: "flex", borderBottom: `1px solid ${C.border}`, background: "#F5F1EC" }}>
            <button style={tabStyle(activeTab === "account")} onClick={() => setActiveTab("account")}> NEW ACCOUNT</button>
            <button style={tabStyle(activeTab === "team")}    onClick={() => setActiveTab("team")}> NEW TEAM</button>
          </div>
        )}

        {/*  NEW ACCOUNT TAB  */}
        {activeTab === "account" && (
          <div style={{ padding: 20, display: "flex", flexDirection: "column", gap: 14 }}>
            {isAdmin && (
              <div>
                <label style={lbl}>ACCOUNT TYPE *</label>
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
                  {[["lead","","Team Lead","Manages their own team"],["employee","","Employee","Regular team member"]].map(([r, ic, ti, de]) => (
                    <button key={r} onClick={() => setForm(f => ({ ...f, newRole: r, assignedLead: "" }))}
                      style={{ padding: "11px 13px", borderRadius: 9, border: `1px solid ${form.newRole === r ? C.accent : C.border}`, background: form.newRole === r ? "rgba(59,130,246,.1)" : "transparent", color: form.newRole === r ? C.accent : C.muted, textAlign: "left", cursor: "pointer" }}>
                      <div style={{ display: "flex", alignItems: "center", gap: 7, marginBottom: 3 }}>
                        <span style={{ fontSize: 18 }}>{ic}</span>
                        <span style={{ fontSize: 12, fontWeight: 700, fontFamily: SYNE }}>{ti}</span>
                      </div>
                      <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{de}</div>
                    </button>
                  ))}
                </div>
              </div>
            )}
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
              <div><label style={lbl}>FULL NAME *</label><input type="text" placeholder="John Smith" value={form.name} onChange={e => setForm(f => ({ ...f, name: e.target.value }))} style={inp} /></div>
              <div>
                <label style={lbl}>EMAIL *</label>
                <input
                  type="email"
                  placeholder="john@workpulse.io"
                  value={form.email}
                  onChange={e => setForm(f => ({ ...f, email: e.target.value }))}
                  style={{ ...inp, borderColor: createEmailDupe ? C.red : C.border, background: createEmailDupe ? `${C.red}08` : inp.background }}
                />
                {createEmailDupe && (
                  <div style={{ marginTop: 4, fontSize: 10, color: C.red, fontFamily: MONO, display: "flex", alignItems: "center", gap: 4 }}>
                     This email is already registered to another account
                  </div>
                )}
              </div>
            </div>
            <div>
              <label style={lbl}>PASSWORD * (min 6 chars)</label>
              <div style={{ position: "relative" }}>
                <input type={showPw ? "text" : "password"} value={form.password} onChange={e => setForm(f => ({ ...f, password: e.target.value }))} style={{ ...inp, paddingRight: 36 }} />
                <button onClick={() => setShowPw(v => !v)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", fontSize: 15, color: C.muted, padding: 0, lineHeight: 1 }}>{showPw ? <EyeOffIcon /> : <EyeIcon />}</button>
              </div>
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
              <div>
                <label style={lbl}>TEAM {form.newRole === "lead" ? "*" : <span style={{ color: C.muted, fontWeight: 400 }}>(optional)</span>}</label>
                {isAdmin
                  ? (
                    <>
                      <select
                        value={form.team}
                        onChange={e => setForm(f => ({ ...f, team: e.target.value, customTeam: "" }))}
                        style={{ ...inp, borderColor: form.team === "__custom__" ? C.pink : C.border }}
                      >
                        <option value="">Select...</option>
                        {dynamicTeamOpts.map(t => <option key={t} value={t}>{t}</option>)}
                        <option disabled style={{ color: C.border }}></option>
                        <option value="__custom__"> Custom Team</option>
                      </select>
                      {form.team === "__custom__" && (
                        <div style={{ marginTop: 7, position: "relative" }}>
                          <input
                            type="text"
                            autoFocus
                            placeholder="e.g. Marketing, Growth, DevOps"
                            value={form.customTeam}
                            onChange={e => setForm(f => ({ ...f, customTeam: e.target.value }))}
                            style={{ ...inp, borderColor: form.customTeam.trim() ? C.pink : C.border, paddingLeft: 34 }}
                          />
                          <span style={{ position: "absolute", left: 11, top: "50%", transform: "translateY(-50%)", fontSize: 14, pointerEvents: "none" }}></span>
                          {form.customTeam.trim() && (
                            <div style={{ marginTop: 5, display: "flex", alignItems: "center", gap: 5, fontSize: 10, color: C.pink, fontFamily: MONO }}>
                              <span>New team will be created:</span>
                              <span style={{ fontWeight: 700, padding: "1px 7px", borderRadius: 5, background: `${C.pink}18`, border: `1px solid ${C.pink}35` }}>{form.customTeam.trim()}</span>
                            </div>
                          )}
                        </div>
                      )}
                    </>
                  )
                  : <div style={{ ...inp, color: C.dim, display: "flex", alignItems: "center" }}>{myLead?.team || ""}</div>
                }
              </div>
              <div><label style={lbl}>POSITION</label><input type="text" placeholder="e.g. Frontend Dev" value={form.pos} onChange={e => setForm(f => ({ ...f, pos: e.target.value }))} style={inp} /></div>
            </div>
            {isAdmin && form.newRole === "employee" && (
              <div><label style={lbl}>ASSIGN TO LEAD *</label>
                <select value={form.assignedLead} onChange={e => setForm(f => ({ ...f, assignedLead: e.target.value }))} style={inp}>
                  <option value="">Select a lead...</option>
                  {leads.map(l => <option key={l.id} value={l.leadId}>{l.name}  {l.team}</option>)}
                </select>
              </div>
            )}
            {form.name && form.email && (
              <div style={{ background: "#F5F1EC", border: `1px solid ${C.border}`, borderRadius: 9, padding: "10px 14px", display: "flex", alignItems: "center", gap: 10 }}>
                <Avatar initials={getInitials(form.name)} index={3} size={36} radius={9} />
                <div style={{ flex: 1 }}>
                  <div style={{ fontSize: 12, fontWeight: 600, color: "#0A0A0A" }}>{form.name}</div>
                  <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{form.email}</div>
                </div>
                <div style={{ display: "flex", flexDirection: "column", alignItems: "flex-end", gap: 4 }}>
                  <RoleBadge role={form.newRole} />
                  {(form.team === "__custom__" ? form.customTeam.trim() : form.team) && (
                    <span style={{ fontSize: 9, color: form.team === "__custom__" ? C.pink : C.dim, fontFamily: MONO }}>
                      {form.team === "__custom__" ? ` ${form.customTeam.trim()}` : form.team}
                    </span>
                  )}
                </div>
              </div>
            )}
            {err && <div style={{ background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 7, padding: "9px 12px", fontSize: 11, color: C.red }}> {err}</div>}
            <div style={{ display: "flex", gap: 9, marginTop: 2 }}>
              <button onClick={() => setPage("manageusers")} style={{ flex: 1, padding: "11px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>View Users</button>
              <button onClick={submit} disabled={done} style={{ flex: 3, padding: "11px", borderRadius: 8, border: "none", background: done ? C.green : GRAD_ACC, color: "#fff", fontSize: 13, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>
                {done ? "  Created!" : `  Create ${form.newRole === "lead" ? "Lead" : "Employee"}`}
              </button>
            </div>
          </div>
        )}

        {/*  NEW TEAM TAB  */}
        {activeTab === "team" && (
          <div style={{ padding: 20, display: "flex", flexDirection: "column", gap: 18 }}>

            {/* Team Name input */}
            <div>
              <label style={lbl}>TEAM NAME *</label>
              <input
                type="text"
                placeholder="e.g. Marketing, Sales, DevOps..."
                value={teamForm.teamName}
                onChange={e => setTeamForm(f => ({ ...f, teamName: e.target.value }))}
                style={inp}
              />
            </div>

            {/* Lead selector */}
            <div>
              <label style={lbl}>LEAD NAME *</label>
              <select
                value={teamForm.leadId}
                onChange={e => setTeamForm(f => ({ ...f, leadId: e.target.value, memberIds: [] }))}
                style={inp}
              >
                <option value="">Select a Lead...</option>
                {leads.map(l => (
                  <option key={l.id} value={l.id}>{l.name}  {l.team}</option>
                ))}
              </select>
              {selectedLead && (
                <div style={{ marginTop: 6, display: "flex", alignItems: "center", gap: 8, padding: "7px 11px", background: "rgba(59,130,246,.07)", borderRadius: 7, border: `1px solid ${C.accent}25` }}>
                  <Avatar initials={selectedLead.avatar || getInitials(selectedLead.name)} index={0} size={28} radius={7} />
                  <div>
                    <div style={{ fontSize: 11, fontWeight: 600, color: "#0A0A0A" }}>{selectedLead.name}</div>
                    <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO }}>{selectedLead.team}  Team Lead</div>
                  </div>
                </div>
              )}
            </div>

            {/* Team Members multi-select checklist */}
            <div>
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 6 }}>
                <label style={lbl}>TEAM MEMBERS * <span style={{ color: C.accent }}>({teamForm.memberIds.length} selected)</span></label>
                {teamForm.memberIds.length > 0 && (
                  <button onClick={() => setTeamForm(f => ({ ...f, memberIds: [] }))}
                    style={{ fontSize: 9, color: C.muted, background: "none", border: "none", cursor: "pointer", fontFamily: MONO }}>
                    Clear all
                  </button>
                )}
              </div>
              <div style={{ border: `1px solid ${C.border}`, borderRadius: 9, overflow: "hidden", maxHeight: 260, overflowY: "auto" }}>
                {emps.length === 0 && (
                  <div style={{ padding: "18px", textAlign: "center", fontSize: 11, color: C.muted, fontFamily: MONO }}>No employees found</div>
                )}
                {emps.map((emp, i) => {
                  const checked = teamForm.memberIds.includes(emp.id);
                  return (
                    <div key={emp.id}
                      onClick={() => toggleMember(emp.id)}
                      style={{ display: "flex", alignItems: "center", gap: 10, padding: "10px 13px",
                        borderTop: i > 0 ? `1px solid ${C.border}` : "none",
                        background: checked ? "rgba(59,130,246,.08)" : "transparent",
                        cursor: "pointer", transition: "background .12s" }}>
                      {/* Checkbox */}
                      <div style={{ width: 16, height: 16, borderRadius: 4, border: `1.5px solid ${checked ? C.accent : C.border}`,
                        background: checked ? C.accent : "transparent", display: "flex", alignItems: "center", justifyContent: "center",
                        flexShrink: 0, transition: "all .12s" }}>
                        {checked && <span style={{ fontSize: 10, color: "#fff", lineHeight: 1 }}></span>}
                      </div>
                      <Avatar initials={emp.avatar || getInitials(emp.name)} index={i + 1} size={28} radius={7} />
                      <div style={{ flex: 1 }}>
                        <div style={{ fontSize: 11, fontWeight: 600, color: checked ? C.text : C.dim }}>{emp.name}</div>
                        <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO }}>{emp.pos || "Employee"}  {emp.team || "Unassigned"}</div>
                      </div>
                      {emp.leadId && emp.leadId !== teamForm.leadId && (
                        <span style={{ fontSize: 9, color: C.amber, fontFamily: MONO, background: `${C.amber}22`, border: `1px solid ${C.amber}55`, padding: "2px 7px", borderRadius: 4, fontWeight: 700, letterSpacing: ".03em" }}>
                           Reassign
                        </span>
                      )}
                    </div>
                  );
                })}
              </div>
              <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginTop: 5 }}>
                Click to select/deselect  Multiple employees can be selected
              </div>
            </div>

            {/* Summary preview */}
            {selectedLead && teamForm.memberIds.length > 0 && (
              <div style={{ background: "#F5F1EC", border: `1px solid ${C.border}`, borderRadius: 9, padding: "12px 14px" }}>
                <div style={{ fontSize: 10, fontWeight: 600, color: C.accent, fontFamily: MONO, marginBottom: 8 }}> TEAM PREVIEW</div>
                <div style={{ fontSize: 11, color: C.dim, marginBottom: 4 }}>
                  <span style={{ color: "#0A0A0A", fontWeight: 600 }}>{selectedLead.name}</span> will lead {teamForm.memberIds.length} member{teamForm.memberIds.length > 1 ? "s" : ""} in the <span style={{ color: C.accent, fontWeight: 600 }}>{teamForm.teamName || "new"}</span> team:
                </div>
                <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
                  {teamForm.memberIds.map(id => {
                    const emp = emps.find(e => e.id === id);
                    return emp ? (
                      <span key={id} style={{ fontSize: 10, padding: "3px 8px", borderRadius: 5, background: "rgba(59,130,246,.12)", color: C.accent, fontFamily: MONO }}>
                        {emp.name}
                      </span>
                    ) : null;
                  })}
                </div>
              </div>
            )}

            {teamErr && <div style={{ background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 7, padding: "9px 12px", fontSize: 11, color: C.red }}> {teamErr}</div>}

            <div style={{ display: "flex", gap: 9 }}>
              <button onClick={() => setPage("manageusers")} style={{ flex: 1, padding: "11px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>View Users</button>
              <button onClick={submitTeam} disabled={teamDone} style={{ flex: 3, padding: "11px", borderRadius: 8, border: "none", background: teamDone ? C.green : GRAD_ACC, color: "#fff", fontSize: 13, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>
                {teamDone ? "  Team Created!" : `  Create Team (${teamForm.memberIds.length} members)`}
              </button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

/*  MANAGE USERS PAGE  */
function ManageUsersPage({ role, user, users, setUsers, setPage, reports = [] }) {
  const isAdmin = role === "admin";
  const [filter, setFilter] = useState("all"); const [q, setQ] = useState("");
  const [delId, setDelId] = useState(null); const [editU, setEditU] = useState(null);
  const visible = useMemo(() => isAdmin ? users.filter(u => u.id !== "admin1") : users.filter(u => u.leadId === user.leadId && u.role === "employee"), [users, isAdmin, user]);
  const rows = useMemo(() => visible.filter(u => (filter === "all" || u.role === filter) && (!q || (u.name + u.email).toLowerCase().includes(q.toLowerCase()))), [visible, filter, q]);
  const inputS = { padding: "7px 11px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none" };
  const [delErr, setDelErr] = useState("");
  const [deleting, setDeleting] = useState(false);
  const delTarget      = delId ? users.find(u => u.id === delId) : null;
  const delReportCount = delTarget ? (reports?.filter(r => r.email === delTarget.email).length || 0) : 0;
  const handleDel = async id => {
    const t = users.find(u => u.id === id);
    if (!t) return;
    if (t.role === "lead" && users.some(u => u.role === "employee" && u.leadId === t.leadId)) {
      setDelErr("Cannot delete a Lead who still has employees. Reassign or remove their team members first.");
      return;
    }
    setDeleting(true); setDelErr("");
    try {
      await dbDeleteUser(id);
      /* Reload from DB after deletion  same reason as after creation:
         keeps local state a full exact copy of DB, never a partial list. */
      const freshUsers = await dbLoadUsers();
      if (freshUsers.length > 0) setUsers(freshUsers);
      else setUsers(prev => prev.filter(u => u.id !== id)); // fallback
      setDelId(null);
    } catch (err) {
      setDelErr(err.message || "Delete failed. Please try again.");
    } finally {
      setDeleting(false);
    }
  };
  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 18 }}>
      {isAdmin && (
        <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 14 }}>
          <StatCard icon="👤" label="Total Accounts" value={visible.length}                              sub="Leads + Employees" color={C.accent} />
          <StatCard icon="⭐" label="Leads"           value={visible.filter(u => u.role === "lead").length} sub="Team leaders"   color={C.amber} />
          <StatCard icon="💼" label="Employees"       value={visible.filter(u => u.role === "employee").length} sub="Members"   color={C.green} />
          <StatCard icon="✅" label="Active"          value={visible.filter(u => u.status === "active").length} sub="Active now" color={C.cyan} />
        </div>
      )}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, overflow: "hidden" }}>
        <div style={{ padding: "12px 18px", borderBottom: `1px solid ${C.border}`, display: "flex", gap: 9, alignItems: "center", flexWrap: "wrap" }}>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", flex: 1 }}>{isAdmin ? " All Portal Accounts" : " My Team Members"}</div>
          <input type="text" placeholder=" Search..." value={q} onChange={e => setQ(e.target.value)} style={{ ...inputS, width: 190 }} />
          {isAdmin && (
            <div style={{ display: "flex", gap: 5 }}>
              {[["all","All"],["lead","Leads"],["employee","Emps"]].map(([f, l]) => (
                <button key={f} onClick={() => setFilter(f)} style={{ padding: "5px 10px", borderRadius: 6, border: `1px solid ${filter === f ? C.accent : C.border}`, background: filter === f ? "rgba(59,130,246,.15)" : "transparent", color: filter === f ? C.accent : C.muted, fontSize: 11, fontWeight: 600, cursor: "pointer" }}>{l}</button>
              ))}
            </div>
          )}
          <button onClick={() => setPage("createuser")} style={{ padding: "7px 13px", borderRadius: 7, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 11, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}> {isAdmin ? "Create" : "Add Member"}</button>
        </div>
        <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse" }}>
            <thead><tr style={{ background: "#F5F1EC" }}>
              {["User", isAdmin && "Role", "Team", "Position", isAdmin && "Lead", "Status", "Created", "Actions"].filter(Boolean).map(h => (
                <th key={h} style={{ padding: "8px 12px", textAlign: "left", fontSize: 10, fontWeight: 600, color: C.muted, fontFamily: MONO, letterSpacing: ".05em", whiteSpace: "nowrap" }}>{h.toUpperCase()}</th>
              ))}
            </tr></thead>
            <tbody>
              {rows.map((u, i) => {
                const asgLead = u.role === "employee" ? users.find(l => l.role === "lead" && l.leadId === u.leadId) : null;
                const isMe = u.id === user.id;
                return (
                  <tr key={u.id} style={{ borderTop: `1px solid ${C.border}`, opacity: isMe ? .8 : 1 }}>
                    <td style={{ padding: "10px 12px" }}>
                      <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                        <Avatar initials={u.avatar} index={i} size={30} radius={7} />
                        <div>
                          <div style={{ fontSize: 13, fontWeight: 600, color: "#0A0A0A", display: "flex", alignItems: "center", gap: 5 }}>
                            {u.name}{isMe && <span style={{ fontSize: 9, padding: "1px 5px", borderRadius: 6, background: `${C.accent}20`, color: C.accent, fontFamily: MONO }}>YOU</span>}
                          </div>
                          <div style={{ fontSize: 12, color: C.dim, fontFamily: MONO }}>{u.email}</div>
                        </div>
                      </div>
                    </td>
                    {isAdmin && <td style={{ padding: "10px 12px" }}><RoleBadge role={u.role} /></td>}
                    <td style={{ padding: "10px 12px", fontSize: 11, color: C.dim }}>{u.team || ""}</td>
                    <td style={{ padding: "10px 12px", fontSize: 10, color: C.muted, fontFamily: MONO, maxWidth: 120, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{u.pos || ""}</td>
                    {isAdmin && <td style={{ padding: "10px 12px", fontSize: 11, color: C.muted }}>{asgLead ? asgLead.name : u.role === "lead" ? <span style={{ fontSize: 9, color: C.accent, fontFamily: MONO }}>LEAD</span> : ""}</td>}
                    <td style={{ padding: "10px 12px" }}><AccBadge status={u.status || "active"} /></td>
                    <td style={{ padding: "10px 12px", fontSize: 9, color: C.muted, fontFamily: MONO, whiteSpace: "nowrap" }}>{u.createdAt ? new Date(u.createdAt).toLocaleDateString("en-US", { month: "short", day: "numeric", year: "2-digit" }) : "System"}</td>
                    <td style={{ padding: "10px 12px" }}>
                      <div style={{ display: "flex", gap: 4 }}>
                        <button onClick={() => setEditU(u)} style={{ padding: "3px 9px", borderRadius: 5, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 10, cursor: "pointer" }}>✏️</button>
                        {!isMe && <button onClick={() => setDelId(u.id)} style={{ padding: "3px 9px", borderRadius: 5, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 10, cursor: "pointer" }}>🗑️</button>}
                      </div>
                    </td>
                  </tr>
                );
              })}
              {rows.length === 0 && <tr><td colSpan="8" style={{ padding: "32px", textAlign: "center", color: C.muted, fontSize: 12 }}>No users found</td></tr>}
            </tbody>
          </table>
        </div>
        <div style={{ padding: "9px 18px", borderTop: `1px solid ${C.border}`, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <span style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{rows.length} of {visible.length} accounts</span>
        </div>
      </div>
      {delId && (
        <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.55)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 16 }}>
          <div style={{ background: C.card, border: `1px solid ${C.red}40`, borderRadius: 14, padding: 28, maxWidth: 400, width: "100%", textAlign: "center", boxShadow: "0 20px 60px rgba(0,0,0,.4)" }}>
            <div style={{ fontSize: 40, marginBottom: 12 }}>⚠️</div>
            <div style={{ fontFamily: SYNE, fontSize: 16, fontWeight: 700, color: "#0A0A0A", marginBottom: 6 }}>Delete Account?</div>
            <div style={{ fontSize: 13, color: C.dim, marginBottom: 6 }}>
              <strong>{delTarget?.name}</strong>  <span style={{ fontFamily: MONO, fontSize: 11, color: C.muted }}>{delTarget?.role}</span>
            </div>
            <div style={{ fontSize: 13, color: C.dim, fontFamily: MONO, marginBottom: 14 }}>{delTarget?.email}</div>
            <div style={{ background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 9, padding: "10px 14px", fontSize: 11, color: C.red, marginBottom: 16, textAlign: "left", lineHeight: 1.7 }}>
               This will permanently delete:<br />
               Their account and login access<br />
               <strong>{delReportCount} submitted report{delReportCount !== 1 ? "s" : ""}</strong> from the database<br />
              This action <strong>cannot be undone</strong>.
            </div>
            {delErr && (
              <div style={{ background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red, marginBottom: 12, textAlign: "left" }}>
                 {delErr}
              </div>
            )}
            <div style={{ display: "flex", gap: 9 }}>
              <button onClick={() => { setDelId(null); setDelErr(""); }} disabled={deleting}
                style={{ flex: 1, padding: "10px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>
                Cancel
              </button>
              <button onClick={() => handleDel(delId)} disabled={deleting}
                style={{ flex: 1, padding: "10px", borderRadius: 8, border: "none", background: deleting ? C.muted : C.red, color: "#fff", fontSize: 12, fontWeight: 700, fontFamily: SYNE, cursor: deleting ? "wait" : "pointer", opacity: deleting ? .7 : 1 }}>
                {deleting ? "Deleting" : "Yes, Delete"}
              </button>
            </div>
          </div>
        </div>
      )}
      {editU && <EditUserModal editedUser={editU} users={users} setUsers={setUsers} isAdmin={isAdmin} currentUser={user} onClose={() => setEditU(null)} />}
    </div>
  );
}

/* VGL logo — module-level so both Sidebar and LoginPage can use it */
const VGL_LOGO = "data:image/jpeg;base64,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";

/*  SIDEBAR  */
function Sidebar({ role, page, setPage, collapsed, setCollapsed, user, onLogout }) {
  const adminMenu = [
    { k: "dashboard",   label: "Dashboard", icon: "📊" },
    { k: "teams",       label: "Teams", icon: "👥" },
    { k: "reports",     label: "Reports", icon: "📋" },
    { k: "analytics",   label: "Analytics", icon: "📈" },
    { k: "_div1" },
    { k: "manageusers", label: "Manage Users", icon: "👤" },
    { k: "createuser",  label: "Create User/Team", icon: "➕" },
    { k: "_div2" },
    { k: "profile",     label: "Profile", icon: "🪪" },
    { k: "settings",    label: "Settings", icon: "⚙️" },
    { k: "_logout" },
  ];
  const leadMenu = [
    { k: "logtime",      label: "Log Time", icon: "⏱️" },
    { k: "dashboard",    label: "Dashboard", icon: "📊" },
    { k: "analytics",    label: "Analytics", icon: "📈" },
    { k: "teamreports",  label: "Team Reports", icon: "📋" },
    { k: "_div1" },
    { k: "manageusers",  label: "Manage Team", icon: "👥" },
    { k: "_div2" },
    { k: "profile",      label: "Profile", icon: "🪪" },
    { k: "settings",     label: "Settings", icon: "⚙️" },
    { k: "_logout" },
  ];
  const empMenu = [
    { k: "logtime",    label: "Log Time", icon: "⏱️" },
    { k: "dashboard",  label: "Dashboard", icon: "📊" },
    { k: "analytics",  label: "Analytics", icon: "📈" },
    { k: "myreports",  label: "My Reports", icon: "📋" },
    { k: "_div1" },
    { k: "profile",    label: "Profile", icon: "🪪" },
    { k: "settings",   label: "Settings", icon: "⚙️" },
    { k: "_logout" },
  ];
  const menus = role === "admin" ? adminMenu : role === "lead" ? leadMenu : empMenu;
  const rg = role === "admin" ? GRAD_ADMIN : role === "lead" ? GRAD_LEAD : GRAD_EMP;
  const [clickedKey, setClickedKey] = useState(null);
  const handleNavClick = (k, cb) => { setClickedKey(k); setTimeout(() => setClickedKey(null), 550); cb(); };

  return (
    <aside style={{ width: collapsed ? 64 : 228, height: "100vh", position: "sticky", top: 0, background: C.sidebar, borderRight: "none", display: "flex", flexDirection: "column", transition: "width .22s ease", flexShrink: 0, zIndex: 20, backdropFilter: "blur(0px)" }}>
      <div style={{ padding: collapsed ? "16px 12px" : "16px", borderBottom: `1px solid ${C.border}`, display: "flex", alignItems: "center", gap: 8, overflow: "hidden" }}>
        <div
          onMouseEnter={e => { e.currentTarget.style.transform = "scale(1.12) rotate(-8deg)"; e.currentTarget.style.boxShadow = `0 6px 16px -4px ${C.accent}aa`; }}
          onMouseLeave={e => { e.currentTarget.style.transform = "none"; e.currentTarget.style.boxShadow = `0 3px 10px -3px ${C.accent}66`; }}
          style={{ width: 32, height: 32, borderRadius: 8, background: GRAD_ACC, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0, fontSize: 14, cursor: "pointer", transition: "transform .3s cubic-bezier(.34,1.56,.64,1), box-shadow .3s ease", boxShadow: `0 3px 10px -3px ${C.accent}66` }}>⏱️</div>
        {!collapsed && <div style={{ overflow: "hidden" }}>
          <div style={{ fontFamily: SYNE, fontSize: 16, fontWeight: 800, whiteSpace: "nowrap", background: GRAD_ACC, WebkitBackgroundClip: "text", backgroundClip: "text", WebkitTextFillColor: "transparent", letterSpacing: ".3px" }}>Timezen</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, whiteSpace: "nowrap" }}>Monitoring Portal</div>
        </div>}
        <button
          onClick={() => setCollapsed(!collapsed)}
          title={collapsed ? "Expand sidebar" : "Collapse sidebar"}
          style={{ marginLeft: "auto", background: "transparent", border: "none", color: C.muted, fontSize: 0, padding: 2, width: 18, height: 18, flexShrink: 0, cursor: "pointer" }}
        />
      </div>

      <nav style={{ flex: 1, padding: "8px 6px", display: "flex", flexDirection: "column", gap: 2, overflowY: "auto" }}>
        {menus.map(item => {
          if (item.k.startsWith("_div")) return <div key={item.k} style={{ height: 1, background: C.border, margin: "4px 4px" }} />;
          if (item.k === "_logout") return (
            <button key="_logout" onClick={onLogout} title={collapsed ? "Logout" : ""}
              style={{ width: "100%", display: "flex", alignItems: "center", gap: 8, padding: collapsed ? "9px 12px" : "9px 10px", borderRadius: 7, border: "1px solid transparent", background: "transparent", color: C.red, fontSize: 13, fontWeight: 500, textAlign: "left", cursor: "pointer", transition: "all .13s" }}
              onMouseEnter={e => { e.currentTarget.style.background = `${C.red}12`; e.currentTarget.style.borderColor = `${C.red}30`; }}
              onMouseLeave={e => { e.currentTarget.style.background = "transparent"; e.currentTarget.style.borderColor = "transparent"; }}>
              <span style={{ width: 18, textAlign: "center", flexShrink: 0 }}>🚪</span>
              {!collapsed && <span style={{ whiteSpace: "nowrap" }}>Logout</span>}
            </button>
          );
          const active = page === item.k;
          return (
            <button key={item.k}
              onClick={() => handleNavClick(item.k, () => setPage(item.k))}
              title={collapsed ? item.label : ""}
              onMouseEnter={e => {
                if (!active) { e.currentTarget.style.background = "rgba(59,130,246,.08)"; e.currentTarget.style.color = C.dim; e.currentTarget.style.transform = "translateX(3px)"; }
                const ic = e.currentTarget.querySelector(".sb-ic");
                if (ic) { ic.style.transform = "scale(1.22) rotate(-6deg)"; }
              }}
              onMouseLeave={e => {
                if (!active) { e.currentTarget.style.background = "transparent"; e.currentTarget.style.color = C.muted; e.currentTarget.style.transform = "none"; }
                const ic = e.currentTarget.querySelector(".sb-ic");
                if (ic) { ic.style.transform = "none"; }
              }}
              style={{ width: "100%", position: "relative", display: "flex", alignItems: "center", gap: 8, padding: collapsed ? "9px 12px" : "9px 10px", borderRadius: 7, border: `1px solid ${active ? C.accent + "30" : "transparent"}`, background: active ? "rgba(59,130,246,.17)" : "transparent", color: active ? C.accent : C.muted, fontSize: 13, fontWeight: active ? 600 : 400, textAlign: "left", cursor: "pointer", transition: "all .15s ease", borderLeft: `2px solid ${active ? C.accent : "transparent"}`, overflow: "hidden" }}>
              {clickedKey === item.k && <span aria-hidden="true" style={{ position: "absolute", inset: 0, borderRadius: 7, background: `${C.accent}25`, animation: "wpNavRipple .55s ease forwards", pointerEvents: "none" }} />}
              <span className="sb-ic" style={{ width: 18, textAlign: "center", flexShrink: 0, transition: "transform .2s cubic-bezier(.34,1.56,.64,1)", display: "inline-block" }}>{item.icon}</span>
              {!collapsed && <span style={{ whiteSpace: "nowrap", flex: 1 }}>{item.label}</span>}
              {!collapsed && active && <span style={{ width: 5, height: 5, borderRadius: "50%", background: C.accent, animation: "wpPulseGlow 1.8s ease-in-out infinite", flexShrink: 0 }} />}
            </button>
          );
        })}
      </nav>

      {/* VGL logo at the bottom of the sidebar */}
      <div style={{ padding: collapsed ? "12px 8px" : "12px 14px", borderTop: `1px solid ${C.border}`, display: "flex", alignItems: "center", justifyContent: collapsed ? "center" : "flex-start" }}>
        <img src={VGL_LOGO} alt="Vaibhav Global Limited"
          style={{ height: collapsed ? 22 : 28, width: "auto", objectFit: "contain", display: "block", opacity: 0.85, transition: "height .22s ease" }} />
      </div>

    </aside>
  );
}

/*  TOPBAR  */
function Topbar({ title, subtitle, user, role, notifications, onMarkRead, onMarkAllRead, scrolled }) {
  const [open, setOpen] = useState(false);
  const [ringing, setRinging] = useState(false);
  const unread = notifications.filter(n => !n.read).length;
  const rg = role === "admin" ? GRAD_ADMIN : role === "lead" ? GRAD_LEAD : GRAD_EMP;

  /* Ring automatically on mount if there are unread notifications. */
  useEffect(() => {
    if (unread > 0) {
      const t1 = setTimeout(() => setRinging(true),  600);
      const t2 = setTimeout(() => setRinging(false), 1500);
      return () => { clearTimeout(t1); clearTimeout(t2); };
    }
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  const handleBellClick = () => {
    setOpen(o => !o);
    setRinging(true);
    setTimeout(() => setRinging(false), 900);
  };
  return (
    <header style={{ height: 56, background: C.sidebar, borderBottom: `1px solid ${C.border}`, display: "flex", alignItems: "center", padding: "0 20px", gap: 12, position: "sticky", top: 0, zIndex: 9, flexShrink: 0, transition: "box-shadow .25s ease", boxShadow: scrolled ? "0 4px 24px -4px rgba(0,0,0,0.14)" : "none" }}>
      <div style={{ flex: 1, minWidth: 0 }}>
        <div key={title} style={{ fontFamily: SYNE, fontSize: 17, fontWeight: 700, color: "#0A0A0A", animation: "wpFadeInUp .28s ease both" }}>{title}</div>
        {subtitle && <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{subtitle}</div>}
      </div>
      {role !== "employee" && (
      <div style={{ position: "relative" }}>
        <button onClick={handleBellClick}
          onMouseEnter={e => { e.currentTarget.style.borderColor = C.accent; e.currentTarget.style.background = "rgba(59,130,246,.07)"; e.currentTarget.style.transform = "scale(1.07)"; }}
          onMouseLeave={e => { e.currentTarget.style.borderColor = C.border; e.currentTarget.style.background = "#FFFFFF"; e.currentTarget.style.transform = "none"; }}
          style={{ background: "#FFFFFF", border: `1px solid ${C.border}`, borderRadius: 7, padding: "6px 10px", color: C.dim, fontSize: 14, position: "relative", cursor: "pointer", transition: "all .15s ease" }}>
          <span style={{ display: "inline-block", animation: ringing ? "wpBellRing .9s ease" : "none" }}>🔔</span>
          {unread > 0 && <span style={{ position: "absolute", top: 2, right: 2, width: 8, height: 8, borderRadius: "50%", background: C.red, border: `2px solid ${C.sidebar}`, animation: "wpBadgePop 1.6s ease-in-out infinite" }} />}
        </button>
        {open && (
          <div style={{ position: "absolute", right: 0, top: 46, width: 320, background: "#FFFFFF", border: `1px solid ${C.border}`, borderRadius: 12, overflow: "hidden", boxShadow: "0 20px 56px rgba(0,0,0,.6)", zIndex: 100 }}>
            <div style={{ padding: "10px 14px", borderBottom: `1px solid ${C.border}`, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <span style={{ fontSize: 13, fontWeight: 600, color: "#0A0A0A" }}>
                Notifications{unread > 0 && <span style={{ marginLeft: 6, fontSize: 10, background: C.red, color: "#fff", padding: "1px 5px", borderRadius: 8, fontFamily: MONO }}>{unread}</span>}
              </span>
              {unread > 0 && <span style={{ fontSize: 10, color: C.accent, cursor: "pointer", fontFamily: MONO }} onClick={onMarkAllRead}>Mark all read</span>}
            </div>
            <div style={{ maxHeight: 280, overflowY: "auto" }}>
              {notifications.length === 0 && <div style={{ padding: "24px", textAlign: "center", color: C.muted, fontSize: 12 }}>✅ All caught up!</div>}
              {notifications.map(n => (
                <div key={n.id} onClick={() => { onMarkRead(n.id); setOpen(false); }}
                  onMouseEnter={e => { e.currentTarget.style.background = "rgba(59,130,246,.1)"; e.currentTarget.style.paddingLeft = "17px"; }}
                  onMouseLeave={e => { e.currentTarget.style.background = n.read ? "transparent" : "rgba(59,130,246,.04)"; e.currentTarget.style.paddingLeft = "14px"; }}
                  style={{ padding: "9px 14px", borderBottom: `1px solid ${C.border}`, background: n.read ? "transparent" : "rgba(59,130,246,.04)", display: "flex", gap: 9, alignItems: "flex-start", cursor: "pointer", transition: "background .15s ease, padding-left .15s ease" }}>
                  <span style={{ fontSize: 14, flexShrink: 0 }}>{n.icon}</span>
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ fontSize: 12, color: "#0A0A0A", lineHeight: 1.4 }}>{n.text}</div>
                    <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginTop: 2 }}>{n.time}</div>
                  </div>
                  {!n.read && <div style={{ width: 6, height: 6, borderRadius: "50%", background: C.accent, marginTop: 3, flexShrink: 0 }} />}
                </div>
              ))}
            </div>
          </div>
        )}
      </div>
      )}
      <div
        onMouseEnter={e => { e.currentTarget.style.background = "rgba(59,130,246,.06)"; e.currentTarget.style.borderRadius = "10px"; e.currentTarget.querySelector(".tp-av").style.transform = "scale(1.08)"; e.currentTarget.querySelector(".tp-av").style.boxShadow = "0 0 0 3px rgba(59,130,246,.2)"; }}
        onMouseLeave={e => { e.currentTarget.style.background = "transparent"; e.currentTarget.querySelector(".tp-av").style.transform = "none"; e.currentTarget.querySelector(".tp-av").style.boxShadow = "none"; }}
        style={{ display: "flex", alignItems: "center", gap: 8, flexShrink: 0, padding: "4px 8px", borderRadius: 10, transition: "background .2s ease", cursor: "default" }}>
        <div className="tp-av" style={{ width: 34, height: 34, borderRadius: 9, background: rg, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 12, fontWeight: 700, color: "#fff", transition: "transform .2s cubic-bezier(.34,1.56,.64,1), box-shadow .2s ease" }}>{user.avatar}</div>
        <div>
          <div style={{ fontSize: 12, fontWeight: 600, color: "#0A0A0A" }}>{user.name}</div>
          <div style={{ fontSize: 10, color: C.accent, fontFamily: MONO, textTransform: "capitalize" }}>{role}</div>
        </div>
      </div>
    </header>
  );
}

/*  LOGIN PAGE  */
function LoginPage({ onLogin, users }) {
  const [form, setForm] = useState({ email: "", password: "" });
  const [loading, setLoading] = useState(false); const [err, setErr] = useState("");
  const [showPw, setShowPw] = useState(false);
  const [turnstileToken, setTurnstileToken] = useState(null);
  const [mouse, setMouse] = useState({ x: 0, y: 0 });
  const DEMO_CREDS = [];   // credentials managed via admin portal — VGL_LOGO is module-level
  const _unused = "data:image/jpeg;base64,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";
  const inp = { width: "100%", padding: "11px 14px", borderRadius: 8, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 14, outline: "none", boxSizing: "border-box" };

  const login = async () => {
    setErr("");
    if (!form.email.trim() || !form.password.trim()) { setErr("Enter email and password"); return; }
    if (!turnstileToken) { setErr("Please complete the security check."); return; }
    setLoading(true);
    try {
      const { user: found, token } = await dbServerLogin(form.email.trim(), form.password.trim(), turnstileToken);
      if (found) { setAuthToken(token); onLogin(found); }
      else { setErr("Invalid email or password."); setLoading(false); }
    } catch (e) {
      setErr(e.message || "Invalid email or password.");
      setLoading(false);
    }
  };
  // Turnstile callbacks (set on window so Cloudflare script can call them)
  const turnstileRef = useRef(null);
  const containerRef = useRef(null);
  const handleMouseMove = e => {
    const r = containerRef.current?.getBoundingClientRect();
    if (!r) return;
    setMouse({ x: (e.clientX - r.left) / r.width - 0.5, y: (e.clientY - r.top) / r.height - 0.5 });
  };

  useEffect(() => {
    // Wait until the Turnstile script is fully loaded
    const renderWidget = () => {
      if (turnstileRef.current && window.turnstile) {
        window.turnstile.render(turnstileRef.current, {
          sitekey: import.meta.env.VITE_TURNSTILE_SITE_KEY,
          callback: (token) => setTurnstileToken(token),
          "expired-callback": () => setTurnstileToken(null),
          "error-callback": () => setTurnstileToken(null),
        });
      }
    };

    // If the script already loaded, render immediately
    if (window.turnstile) {
      renderWidget();
    } else {
      // Otherwise wait for the script to finish loading
      const script = document.querySelector(
        'script[src*="challenges.cloudflare.com/turnstile"]'
      );
      if (script) script.addEventListener("load", renderWidget);
    }
  }, []);
  return (
    <div ref={containerRef} onMouseMove={handleMouseMove} style={{ width: "100vw", height: "100vh", display: "flex", overflow: "hidden", background: C.bg, position: "fixed", inset: 0 }}>
      {/*  Left panel  login form  */}
      <div style={{ flex: "0 0 50%", position: "relative", display: "flex", flexDirection: "column", justifyContent: "center", alignItems: "center", padding: "40px 44px", background: "linear-gradient(135deg,#F0EBE3,#E8E0D8)", overflowY: "auto" }}>
        {/* Interactive parallax background */}
        <div aria-hidden="true" style={{ position: "absolute", inset: 0, overflow: "hidden", pointerEvents: "none" }}>
          <div style={{ position: "absolute", width: 440, height: 440, borderRadius: "50%", background: "radial-gradient(circle, rgba(99,102,241,0.11), transparent 65%)", filter: "blur(55px)", top: "-8%", left: "-12%", transform: `translate(${mouse.x * 55}px, ${mouse.y * 40}px)`, transition: "transform 1.5s cubic-bezier(0.25,0.46,0.45,0.94)" }} />
          <div style={{ position: "absolute", width: 370, height: 370, borderRadius: "50%", background: "radial-gradient(circle, rgba(20,184,166,0.09), transparent 65%)", filter: "blur(50px)", bottom: "2%", right: "-8%", transform: `translate(${-mouse.x * 45}px, ${-mouse.y * 32}px)`, transition: "transform 1.5s cubic-bezier(0.25,0.46,0.45,0.94)" }} />
          <div style={{ position: "absolute", width: 270, height: 270, borderRadius: "50%", background: "radial-gradient(circle, rgba(249,115,22,0.07), transparent 65%)", filter: "blur(40px)", top: "45%", left: "55%", transform: `translate(${mouse.x * 28}px, ${-mouse.y * 22}px)`, transition: "transform 1.8s cubic-bezier(0.25,0.46,0.45,0.94)" }} />
          {[{x:"12%",y:"22%",s:4,c:"rgba(99,102,241,0.5)",d:0},{x:"78%",y:"12%",s:3,c:"rgba(20,184,166,0.45)",d:1.3},{x:"88%",y:"58%",s:5,c:"rgba(249,115,22,0.4)",d:0.7},{x:"22%",y:"78%",s:3,c:"rgba(59,130,246,0.5)",d:2.0},{x:"62%",y:"88%",s:4,c:"rgba(99,102,241,0.35)",d:1.0},{x:"8%",y:"52%",s:3,c:"rgba(20,184,166,0.4)",d:2.3}].map((p,i) => (
            <div key={i} style={{ position: "absolute", width: p.s, height: p.s, borderRadius: "50%", background: p.c, left: p.x, top: p.y, animation: `wpParticleFloat ${6+i*0.8}s ease-in-out ${p.d}s infinite` }} />
          ))}
        </div>
        <div style={{ maxWidth: 420, width: "100%", position: "relative", zIndex: 1 }}>
          {/* Brand header with VGL logo */}
          <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 42 }}>
            <div style={{ width: 42, height: 42, borderRadius: 11, background: GRAD_ACC, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 19, flexShrink: 0 }}>⏱️</div>
            <div>
              <div style={{ fontFamily: SYNE, fontSize: 22, fontWeight: 800, color: "#0A0A0A" }}>Timezen</div>
              <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>Employee Monitoring Portal</div>
            </div>
            <div style={{ marginLeft: "auto", display: "flex", alignItems: "center", gap: 8 }}>
              <div style={{ width: 1, height: 36, background: C.border }} />
              <div
                onMouseEnter={e => { e.currentTarget.style.transform = "translateY(-2px)"; e.currentTarget.style.boxShadow = `0 8px 18px -6px ${C.accent}55`; }}
                onMouseLeave={e => { e.currentTarget.style.transform = "none"; e.currentTarget.style.boxShadow = "none"; }}
                style={{ background: "#fff", borderRadius: 8, padding: "3px 7px", display: "flex", alignItems: "center", justifyContent: "center", transition: "transform .25s cubic-bezier(.34,1.56,.64,1), box-shadow .25s ease", animation: "wpPop .6s cubic-bezier(.34,1.56,.64,1) both" }}>
                <img src={VGL_LOGO} alt="Vaibhav Global Limited" style={{ height: 34, width: "auto", objectFit: "contain", display: "block" }} />
              </div>
            </div>
          </div>
          <div style={{ fontFamily: SYNE, fontSize: 30, fontWeight: 800, color: "#0A0A0A", marginBottom: 6, animation: "wpFadeInUp .5s ease .1s backwards" }}>Welcome back</div>
          <div style={{ fontSize: 14, color: C.muted, marginBottom: 28, animation: "wpFadeInUp .5s ease .2s backwards" }}>Sign in to your dashboard</div>

          <div style={{ marginBottom: 12, animation: "wpFadeInUp .5s ease .3s backwards" }}>
            <div style={{ fontSize: 11, fontWeight: 600, color: form.email ? C.accent : C.dim, marginBottom: 5, fontFamily: MONO, letterSpacing: ".05em", transition: "color .2s" }}>EMAIL</div>
            <input type="email" placeholder="Enter your email" value={form.email} onChange={e => setForm(p => ({ ...p, email: e.target.value }))} style={inp} onKeyDown={e => e.key === "Enter" && login()} />
          </div>
          <div style={{ marginBottom: 12, animation: "wpFadeInUp .5s ease .4s backwards" }}>
            <div style={{ fontSize: 11, fontWeight: 600, color: form.password ? C.accent : C.dim, marginBottom: 5, fontFamily: MONO, letterSpacing: ".05em", transition: "color .2s" }}>PASSWORD</div>
            <div style={{ position: "relative" }}>
              <input type={showPw ? "text" : "password"} placeholder="" value={form.password} onChange={e => setForm(p => ({ ...p, password: e.target.value }))} style={{ ...inp, paddingRight: 36 }} onKeyDown={e => e.key === "Enter" && login()} />
              <button onClick={() => setShowPw(v => !v)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", fontSize: 15, color: C.muted, padding: 0, lineHeight: 1 }}>{showPw ? <EyeOffIcon /> : <EyeIcon />}</button>
            </div>
          </div>

          {err && <div style={{ background: "rgba(239,68,68,.1)", border: `1px solid ${C.red}40`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red, marginBottom: 12 }}> {err}</div>}
          {/* Cloudflare Turnstile widget */}
          <div
            ref={turnstileRef}
            style={{ marginBottom: 12, marginTop: 4 }}
          ></div>
          <button onClick={login} disabled={loading}
            onMouseEnter={e => { if (!loading) { e.currentTarget.style.transform = "translateY(-2px)"; e.currentTarget.style.boxShadow = `0 14px 28px -8px ${C.accent}88`; } }}
            onMouseLeave={e => { e.currentTarget.style.transform = "none"; e.currentTarget.style.boxShadow = "none"; }}
            style={{ width: "100%", padding: "13px", borderRadius: 9, border: "none", background: loading ? C.border : GRAD_ACC, color: "#fff", fontSize: 15, fontWeight: 700, fontFamily: SYNE, cursor: loading ? "not-allowed" : "pointer", display: "flex", alignItems: "center", justifyContent: "center", gap: 8, marginTop: 4, transition: "transform .2s cubic-bezier(.34,1.56,.64,1), box-shadow .2s ease", animation: "wpFadeInUp .5s ease .5s backwards" }}>
            {loading ? <span style={{ display: "flex", alignItems: "center", gap: 8 }}><span style={{ display: "inline-block", width: 14, height: 14, border: "2px solid rgba(255,255,255,.3)", borderTopColor: "#fff", borderRadius: "50%", animation: "wpSpin .7s linear infinite" }} />Signing in...</span> : "🔐 Sign In"}
          </button>

          <div style={{ marginTop: 20, background: "rgba(99,102,241,.06)", border: `1px solid ${C.accent2}25`, borderRadius: 9, padding: "10px 14px" }}>
            <div style={{ fontSize: 11, fontWeight: 600, color: C.accent2, fontFamily: MONO, marginBottom: 4 }}> Access Policy</div>
            <div style={{ fontSize: 11, color: C.muted, lineHeight: 1.6 }}>Accounts are managed by Admins and Team Leads.</div>
          </div>
        </div>
      </div>

      {/*  Right panel  logo + branding  */}
      <div style={{ flex: "0 0 50%", position: "relative", display: "flex", flexDirection: "column", justifyContent: "center", alignItems: "center", padding: 44, background: "linear-gradient(135deg,#FAF7F4 0%,#F0EBE3 100%)", overflowY: "auto" }}>
        {/* Interactive parallax background */}
        <div aria-hidden="true" style={{ position: "absolute", inset: 0, overflow: "hidden", pointerEvents: "none" }}>
          <div style={{ position: "absolute", width: 480, height: 480, borderRadius: "50%", background: "radial-gradient(circle, rgba(59,130,246,0.10), transparent 65%)", filter: "blur(55px)", top: "-5%", right: "-10%", transform: `translate(${-mouse.x * 50}px, ${mouse.y * 38}px)`, transition: "transform 1.5s cubic-bezier(0.25,0.46,0.45,0.94)" }} />
          <div style={{ position: "absolute", width: 390, height: 390, borderRadius: "50%", background: "radial-gradient(circle, rgba(139,92,246,0.09), transparent 65%)", filter: "blur(50px)", bottom: "0%", left: "-5%", transform: `translate(${mouse.x * 42}px, ${-mouse.y * 30}px)`, transition: "transform 1.5s cubic-bezier(0.25,0.46,0.45,0.94)" }} />
          <div style={{ position: "absolute", width: 290, height: 290, borderRadius: "50%", background: "radial-gradient(circle, rgba(16,185,129,0.08), transparent 65%)", filter: "blur(40px)", top: "55%", left: "35%", transform: `translate(${-mouse.x * 25}px, ${mouse.y * 20}px)`, transition: "transform 1.8s cubic-bezier(0.25,0.46,0.45,0.94)" }} />
          {[{x:"18%",y:"18%",s:3,c:"rgba(59,130,246,0.5)",d:0.4},{x:"80%",y:"25%",s:4,c:"rgba(139,92,246,0.45)",d:1.6},{x:"70%",y:"75%",s:3,c:"rgba(16,185,129,0.4)",d:0.2},{x:"15%",y:"70%",s:5,c:"rgba(59,130,246,0.35)",d:2.4},{x:"50%",y:"10%",s:3,c:"rgba(249,115,22,0.4)",d:0.9},{x:"88%",y:"50%",s:4,c:"rgba(139,92,246,0.35)",d:1.8}].map((p,i) => (
            <div key={i} style={{ position: "absolute", width: p.s, height: p.s, borderRadius: "50%", background: p.c, left: p.x, top: p.y, animation: `wpParticleFloat ${7+i*0.9}s ease-in-out ${p.d}s infinite` }} />
          ))}
        </div>
        <div style={{ maxWidth: 340, textAlign: "center", display: "flex", flexDirection: "column", alignItems: "center", gap: 28, position: "relative", zIndex: 1 }}>

          {/* Logo with drop-shadow effect */}
          <div style={{ position: "relative", display: "inline-flex", alignItems: "center", justifyContent: "center" }}>
            {/* Breathing colour glow behind the logo */}
            <div aria-hidden="true" style={{ position: "absolute", width: 280, height: 280, borderRadius: "50%", background: "radial-gradient(circle, rgba(59,130,246,.20), rgba(99,102,241,.10) 45%, transparent 70%)", filter: "blur(6px)", animation: "wpGlowBreath 5s ease-in-out infinite", pointerEvents: "none" }} />
            {/* Blurred shadow layer */}
            <img
              src="data:image/png;base64,/9j/4AAQSkZJRgABAQAAAQABAAD/4gHYSUNDX1BST0ZJTEUAAQEAAAHIAAAAAAQwAABtbnRyUkdCIFhZWiAH4AABAAEAAAAAAABhY3NwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQAA9tYAAQAAAADTLQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAlkZXNjAAAA8AAAACRyWFlaAAABFAAAABRnWFlaAAABKAAAABRiWFlaAAABPAAAABR3dHB0AAABUAAAABRyVFJDAAABZAAAAChnVFJDAAABZAAAAChiVFJDAAABZAAAAChjcHJ0AAABjAAAADxtbHVjAAAAAAAAAAEAAAAMZW5VUwAAAAgAAAAcAHMAUgBHAEJYWVogAAAAAAAAb6IAADj1AAADkFhZWiAAAAAAAABimQAAt4UAABjaWFlaIAAAAAAAACSgAAAPhAAAts9YWVogAAAAAAAA9tYAAQAAAADTLXBhcmEAAAAAAAQAAAACZmYAAPKnAAANWQAAE9AAAApbAAAAAAAAAABtbHVjAAAAAAAAAAEAAAAMZW5VUwAAACAAAAAcAEcAbwBvAGcAbABlACAASQBuAGMALgAgADIAMAAxADb/2wBDAAUDBAQEAwUEBAQFBQUGBwwIBwcHBw8LCwkMEQ8SEhEPERETFhwXExQaFRERGCEYGh0dHx8fExciJCIeJBweHx7/2wBDAQUFBQcGBw4ICA4eFBEUHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh7/wAARCAF7AYkDASIAAhEBAxEB/8QAHQABAAEEAwEAAAAAAAAAAAAAAAEFBgcIAgMECf/EAE0QAAEDAwEFAwgGBwQJAwUAAAEAAgMEBREGBxIhMUFRYYEIExQiMnGRoSNCUrHB0RUkM0NicvAXVoKSFjRTVHOissLhJWOTVWSDlPH/xAAbAQEAAQUBAAAAAAAAAAAAAAAABAECAwUGB//EADURAQACAgECAwUGBgIDAQAAAAABAgMEEQUxBhIhEzJBkaEiQlFhcYEUQ1Kx0eEjMxUWwfH/2gAMAwEAAhEDEQA/ANy0REBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERARFBOEEoqBqHWek9PVbKS+6jtdtqHs842KpqmscW5IzgnOOB49ypv9qWzn+++n/8A96P81fGK8xzFZU5heKK17ZtD0NdLhDb7dq2y1dXO7cihirGOc93YBniVc7TkK21ZrPFo4VSidVSNVamsWlbe24ahulPbqV8gibJM7ALzkgDwB+CpETM8QcquisAbZ9l/98rb8Xfkp/tm2X/3zt3/ADfksvsMv9M/JTmF/IrB/tm2X/3zt3/N+Sg7Z9mHTWVuP+b8k9hl/pn5HML/AEVK0vqKy6ntgudguUFwo98s87EcjeHMcevEKqrFMTHpKoi4yPaxhe4hrWjJJ5AKw3bZdmDXFrtZ23IOOBcR9yvrjtf3Y5U5X8isH+2bZf8A3zt3/N+SuLSerdOasppqjTl3pblFA8MldC4+o4jIyDx4qtsWSsczWYOYVxEBRY1RERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBW3tI1fa9D6SrNQ3V2Y4G7sUQOHTyn2WN7yfgMnkCq/Uzw01PJUVErIYYmF8kj3ANY0DJJJ5ABaJeUPtMl2h6uIo5HtsVvLo6FnEec4+tMR2uxwHQAdcqZpas7OTj4R3W2txCytaakumrtTVuoLxN52rq37xAPqxt+qxo6NAwAqMiLsK1isRERxCN3dlNNNTVEdRTyvimicHxvYcOY4HIII5EHHFb3+T3tKh2haOa6pext8oAIq+MYG+fqygdjgPAhw6LQxXRsv1pctB6wpNQW4l4jO5UwF2BUQkjeYfgMHoQD0UHqGpGxjn8YXUtxL6LF27xdge9aL+UxtFOudcupqCfestqLoKTdPqyvz68vfkgAdzRyJKzh5Su1OO3bLrdDYXVDKnVNNvQyuYWOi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N7Ruv/zDBXJbfhGJnnXvx+Uuj1vElo9M1efzhghFk65bNqJ5LqCvmgJ+rIA8fgfvVu1+gL/TZMLYKpvTzb8HHudhc/seH9/BP/XzH5erc4es6eXtfj9VpoqjV2O80mfSLZVsA5u80SPiOCp7gWkhwII7Vqr4clJ4tWY/ZsK5sd45raJQiIsTJyIpUIrwIpUICJ/XJEj17Kc8CL00tBXVX+rUVTN/w4nO+4Kq0mj9R1JG7bXxtPWRzW48CcqTj08+WeKUmf2YMm1gx+9eI/dQVPgr4otm1ykwauupoB/AC8/gFX7fs5s0WHVUtTUu6guDWn4cfmtrg8N7+XvXy/q1+brunj7W5/RifgqrbtPXq4YNNbpy08nvbuN+Jwsz26xWi3geiW+nicOG+GAu+J4qoBoAwBhbvW8HxHrmyfJqc/iW0+mKnH6sYWrZvVyFr7jXRwj7EQ3nfE8B81dlp0ZYLeWuFGKiQfXnO+fgeA+CuPATHeuh1eiaWt60p6/m02x1Taz+9f0/CPRxjYxgDWtDQOQAwpAGOSnClbWI47NfPr3QFIRFUEREBERAREQEREBERAREQEREBERAREQEREBERAREQFB5qUQRjvUYXLCYVBBGQuiaipKgYqKaGXp67AV6EVtqVt3jlWJmvaVHn0xp+bO9aaQZ+zGG/cvDJobTUhz+jy0/wyv/ADVzYRR76Gtf3scfJmrt569rz81qO2f6dPKGce6Urh/Z7p/7NT/8qu5FgnpGlP8AKj5MsdQ2o+/K027P9OjnDO73yldrNC6aYeNC53vmf+audFdHStOO2OPkpO/sz3vPzUSHSmnofZtNK7+dm99699PbLdBjzFDSxY+xEB9y9iYUmmrhp7tIj9mG2fLb3rT83ENa3kAFPVThMLNERHZicccVyCjHepVQREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREH//Z"
              alt=""
              aria-hidden="true"
              style={{ position: "absolute", width: 220, height: "auto", opacity: 0.18, filter: "blur(18px) brightness(0.3)", transform: "translateY(22px) scaleX(0.85)", pointerEvents: "none", animation: "wpShadowPulse 4.5s ease-in-out 1s infinite" }}
            />
            {/* Actual logo */}
            <img
              src="data:image/png;base64,/9j/4AAQSkZJRgABAQAAAQABAAD/4gHYSUNDX1BST0ZJTEUAAQEAAAHIAAAAAAQwAABtbnRyUkdCIFhZWiAH4AABAAEAAAAAAABhY3NwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQAA9tYAAQAAAADTLQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAlkZXNjAAAA8AAAACRyWFlaAAABFAAAABRnWFlaAAABKAAAABRiWFlaAAABPAAAABR3dHB0AAABUAAAABRyVFJDAAABZAAAAChnVFJDAAABZAAAAChiVFJDAAABZAAAAChjcHJ0AAABjAAAADxtbHVjAAAAAAAAAAEAAAAMZW5VUwAAAAgAAAAcAHMAUgBHAEJYWVogAAAAAAAAb6IAADj1AAADkFhZWiAAAAAAAABimQAAt4UAABjaWFlaIAAAAAAAACSgAAAPhAAAts9YWVogAAAAAAAA9tYAAQAAAADTLXBhcmEAAAAAAAQAAAACZmYAAPKnAAANWQAAE9AAAApbAAAAAAAAAABtbHVjAAAAAAAAAAEAAAAMZW5VUwAAACAAAAAcAEcAbwBvAGcAbABlACAASQBuAGMALgAgADIAMAAxADb/2wBDAAUDBAQEAwUEBAQFBQUGBwwIBwcHBw8LCwkMEQ8SEhEPERETFhwXExQaFRERGCEYGh0dHx8fExciJCIeJBweHx7/2wBDAQUFBQcGBw4ICA4eFBEUHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh7/wAARCAF7AYkDASIAAhEBAxEB/8QAHQABAAEEAwEAAAAAAAAAAAAAAAEFBgcIAgMECf/EAE0QAAEDAwEFAwgGBwQJAwUAAAEAAgMEBREGBxIhMUFRYYEIExQiMnGRoSNCUrHB0RUkM0NicvAXVoKSFjRTVHOissLhJWOTVWSDlPH/xAAbAQEAAQUBAAAAAAAAAAAAAAAABAECAwUGB//EADURAQACAgECAwUGBgIDAQAAAAABAgMEEQUxBhIhEzJBkaEiQlFhcYEUQ1Kx0eEjMxUWwfH/2gAMAwEAAhEDEQA/ANy0REBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERARFBOEEoqBqHWek9PVbKS+6jtdtqHs842KpqmscW5IzgnOOB49ypv9qWzn+++n/8A96P81fGK8xzFZU5heKK17ZtD0NdLhDb7dq2y1dXO7cihirGOc93YBniVc7TkK21ZrPFo4VSidVSNVamsWlbe24ahulPbqV8gibJM7ALzkgDwB+CpETM8QcquisAbZ9l/98rb8Xfkp/tm2X/3zt3/ADfksvsMv9M/JTmF/IrB/tm2X/3zt3/N+Sg7Z9mHTWVuP+b8k9hl/pn5HML/AEVK0vqKy6ntgudguUFwo98s87EcjeHMcevEKqrFMTHpKoi4yPaxhe4hrWjJJ5AKw3bZdmDXFrtZ23IOOBcR9yvrjtf3Y5U5X8isH+2bZf8A3zt3/N+SuLSerdOasppqjTl3pblFA8MldC4+o4jIyDx4qtsWSsczWYOYVxEBRY1RERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBW3tI1fa9D6SrNQ3V2Y4G7sUQOHTyn2WN7yfgMnkCq/Uzw01PJUVErIYYmF8kj3ANY0DJJJ5ABaJeUPtMl2h6uIo5HtsVvLo6FnEec4+tMR2uxwHQAdcqZpas7OTj4R3W2txCytaakumrtTVuoLxN52rq37xAPqxt+qxo6NAwAqMiLsK1isRERxCN3dlNNNTVEdRTyvimicHxvYcOY4HIII5EHHFb3+T3tKh2haOa6pext8oAIq+MYG+fqygdjgPAhw6LQxXRsv1pctB6wpNQW4l4jO5UwF2BUQkjeYfgMHoQD0UHqGpGxjn8YXUtxL6LF27xdge9aL+UxtFOudcupqCfestqLoKTdPqyvz68vfkgAdzRyJKzh5Su1OO3bLrdDYXVDKnVNNvQyuYWOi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N7Ruv/zDBXJbfhGJnnXvx+Uuj1vElo9M1efzhghFk65bNqJ5LqCvmgJ+rIA8fgfvVu1+gL/TZMLYKpvTzb8HHudhc/seH9/BP/XzH5erc4es6eXtfj9VpoqjV2O80mfSLZVsA5u80SPiOCp7gWkhwII7Vqr4clJ4tWY/ZsK5sd45raJQiIsTJyIpUIrwIpUICJ/XJEj17Kc8CL00tBXVX+rUVTN/w4nO+4Kq0mj9R1JG7bXxtPWRzW48CcqTj08+WeKUmf2YMm1gx+9eI/dQVPgr4otm1ykwauupoB/AC8/gFX7fs5s0WHVUtTUu6guDWn4cfmtrg8N7+XvXy/q1+brunj7W5/RifgqrbtPXq4YNNbpy08nvbuN+Jwsz26xWi3geiW+nicOG+GAu+J4qoBoAwBhbvW8HxHrmyfJqc/iW0+mKnH6sYWrZvVyFr7jXRwj7EQ3nfE8B81dlp0ZYLeWuFGKiQfXnO+fgeA+CuPATHeuh1eiaWt60p6/m02x1Taz+9f0/CPRxjYxgDWtDQOQAwpAGOSnClbWI47NfPr3QFIRFUEREBERAREQEREBERAREQEREBERAREQEREBERAREQFB5qUQRjvUYXLCYVBBGQuiaipKgYqKaGXp67AV6EVtqVt3jlWJmvaVHn0xp+bO9aaQZ+zGG/cvDJobTUhz+jy0/wyv/ADVzYRR76Gtf3scfJmrt569rz81qO2f6dPKGce6Urh/Z7p/7NT/8qu5FgnpGlP8AKj5MsdQ2o+/K027P9OjnDO73yldrNC6aYeNC53vmf+audFdHStOO2OPkpO/sz3vPzUSHSmnofZtNK7+dm99699PbLdBjzFDSxY+xEB9y9iYUmmrhp7tIj9mG2fLb3rT83ENa3kAFPVThMLNERHZicccVyCjHepVQREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREBERAREQEREH//Z"
              alt="Company Logo"
              style={{ position: "relative", width: 220, height: "auto", objectFit: "contain", filter: "drop-shadow(0 8px 24px rgba(0,0,0,0.18))", animation: "wpLogoIn .9s cubic-bezier(.34,1.56,.64,1) both, wpFloatLg 4.5s ease-in-out 1s infinite" }}
            />
          </div>

          <div>
            <div style={{ fontFamily: SYNE, fontSize: 25, fontWeight: 800, color: "#0A0A0A", marginBottom: 10, lineHeight: 1.2 }}>Monitor. Track.<br />Grow Together.</div>
            <div style={{ fontSize: 13, color: C.muted, lineHeight: 1.8 }}>Unified portal for daily report tracking,<br />team monitoring, and missing-report alerts.</div>
          </div>

          <div style={{ display: "flex", gap: 7, justifyContent: "center", flexWrap: "wrap" }}>
            {[["📋","Daily Reports"],["⚠️","Missing Alerts"],["📈","Analytics"],["🔐","Secure Access"]].map(([ic, lb]) => (
              <div key={lb} style={{ padding: "7px 14px", borderRadius: 16, border: `1px solid ${C.border}`, fontSize: 12, color: C.dim, display: "flex", alignItems: "center", gap: 6, background: C.card, boxShadow: "0 1px 3px rgba(0,0,0,.04)" }}>
                <span>{ic}</span><span style={{ fontWeight: 500 }}>{lb}</span>
              </div>
            ))}
          </div>

        </div>
      </div>
    </div>
  );
}

/*  APP  */
export default function App() {
  /*  Session persistence via localStorage 
     On mount, read back the last logged-in user so a page
     refresh doesn't force a re-login.  Password hash is never
     stored (the user object returned from /auth/login already
     strips it).  On logout the key is cleared.               */
  const [user, setUser] = useState(() => {
    try {
      const s = localStorage.getItem("wp_session");
      return s ? JSON.parse(s) : null;
    } catch { return null; }
  });
  const [role, setRole] = useState(() => {
    try {
      const s = localStorage.getItem("wp_session");
      return s ? JSON.parse(s).role : null;
    } catch { return null; }
  });
  const [page, setPage] = useState(() => {
    try {
      return localStorage.getItem("wp_page") || "dashboard";
    } catch { return "dashboard"; }
  });
  const [collapsed, setCollapsed] = useState(false);
  const [mainScrolled, setMainScrolled] = useState(false);
  const [users, setUsers] = useState(INITIAL_USERS);
  const [reports, setReports] = useState(INITIAL_REPORTS);
  const [readIds, setReadIds] = useState(new Set());
  const [toast, setToast] = useState(null);

  /*  SQL row-count badge  */
  const [csvRows, setCsvRows] = useState(0);

  /*  Fetch fresh users + reports from SQL  called on mount and on every page navigation  */
  const lastRefreshAt = useRef(0);
  const refreshData = useCallback(() => {
    lastRefreshAt.current = Date.now();
    dbLoadUsers().then(dbUsers => {
      const activeUsers = dbUsers.length > 0 ? dbUsers : [];
      if (dbUsers.length > 0) setUsers(dbUsers);
      return dbLoadReports(activeUsers);
    }).then(loaded => {
      if (loaded.length > 0) setReports(loaded);
      return dbGetRowCount();
    }).then(setCsvRows).catch(console.warn);
  }, []);

  /*  On mount: initial load  */
  useEffect(() => { refreshData(); }, [refreshData]);

  /*  Auto-refresh data every 5 minutes while the user is logged in  */
  useEffect(() => {
    if (!user) return;
    const id = setInterval(refreshData, 5 * 60 * 1000);
    return () => clearInterval(id);
  }, [user, refreshData]);

  /*  Date-rollover guard: check every 60s + on tab focus.
      If the calendar day has changed since the module loaded, do a full
      page reload so DEMO_TODAY and all date-derived constants recompute.  */
  useEffect(() => {
    const checkDate = () => {
      const realToday = _fmt(new Date());
      if (realToday !== DEMO_TODAY) { window.location.reload(); return; }
    };
    const id = setInterval(checkDate, 60_000);
    window.addEventListener("focus", checkDate);
    return () => { clearInterval(id); window.removeEventListener("focus", checkDate); };
  }, []);

  /* Track the highest user count we've ever seen from the DB  used as a
     floor so dbSyncUsers is never called with fewer users than we know exist. */
  const minUserCount = useRef(0);
  useEffect(() => {
    if (users.length > minUserCount.current) minUserCount.current = users.length;
  }, [users]);

  /*  Auto-sync non-password user edits (profile/team/status) to SQL 
     Skip the very first render (initial load from DB) to avoid a
     pointless round-trip that could overwrite data we just loaded.
     Debounced 600ms  if multiple setUsers calls fire in rapid succession
     (e.g. concurrent profile edits), only one sync goes to the server.
     Never sync if local count is below the highest count we've seen.    */
  const isFirstSync  = useRef(true);
  const syncTimer    = useRef(null);
  useEffect(() => {
    if (isFirstSync.current) { isFirstSync.current = false; return; }
    if (users.length === 0) return;
    if (users.length < minUserCount.current) {
      console.warn(`[WorkPulse] Sync skipped  local user count (${users.length}) is below known minimum (${minUserCount.current})`);
      return;
    }
    /* Debounce: cancel any pending sync and restart the 600ms timer */
    clearTimeout(syncTimer.current);
    syncTimer.current = setTimeout(() => {
      dbSyncUsers(users).catch(console.warn);
    }, 600);
  }, [users]);

  const addReport = useCallback(async data => {
    const report = {
      /* Unique per call — Date.now() alone collides when multiple locations are
         submitted in the same millisecond, producing duplicate React keys and
         cross-contaminated dbIds. The random suffix keeps each report distinct. */
      id: `r${Date.now()}_${Math.random().toString(36).slice(2, 8)}`,
      date: DEMO_TODAY,
      submittedAt: new Date().toISOString(),
      ...data,
      email: data.email || "",          // ensure email always present
    };
    setReports(prev => [...prev, report]);

    /*  insert to SQL and show toast based on actual result  */
    try {
      const result = await dbAddReport(report);
      /* Store the DB integer PK so this report can be edited / deleted later */
      if (result.dbId) {
        setReports(prev => prev.map(r => r.id === report.id ? { ...r, dbId: result.dbId } : r));
      }
      setCsvRows(result.count || 0);
      setToast({ msg: " Report submitted & saved to database!", type: "success" });
    } catch (err) {
      console.error("[WorkPulse] DB insert failed:", err);
      setToast({ msg: " Report saved in session but database write failed. Is the server running?", type: "error" });
    }
    setTimeout(() => setToast(null), 3500);
  }, []);

  /* editReport  updates an existing report by id with partial data */
  const editReport = useCallback((id, data) => {
    setReports(prev => {
      const target = prev.find(r => r.id === id);
      if (target) dbUpdateReport(target, data).catch(console.warn);
      return prev.map(r => r.id === id ? { ...r, ...data } : r);
    });
    setToast({ msg: "Report updated successfully!", type: "success" });
    setTimeout(() => setToast(null), 2500);
  }, []);

  /* deleteReport  removes report from state AND from SQL */
  const deleteReport = useCallback((id) => {
    setReports(prev => {
      const target = prev.find(r => r.id === id);
      if (target) dbDeleteReport(target).then(() => dbGetRowCount().then(setCsvRows)).catch(console.warn);
      return prev.filter(r => r.id !== id);
    });
    setToast({ msg: " Report deleted successfully!", type: "success" });
    setTimeout(() => setToast(null), 2500);
  }, []);

  const handleDownloadCSV = () => dbDownloadCSV();
  const handleClearCSV = () => {
    dbClearTimelog(user?.id).then(() => { setCsvRows(0); setToast({ msg: "Time log cleared.", type: "success" }); setTimeout(() => setToast(null), 2500); });
  };

  const rawNotifs = useMemo(() => generateNotifs(reports, users, role, user), [reports, users, role, user]);
  const notifications = rawNotifs.map(n => ({ ...n, read: readIds.has(n.id) }));
  const markRead = id => setReadIds(p => new Set([...p, id]));
  const markAllRead = () => setReadIds(new Set(rawNotifs.map(n => n.id)));

  const handleLogin = u => {
    const landingPage = u.role === "employee" || u.role === "lead" ? "logtime" : "dashboard";
    /* Persist the session, then hard-refresh the whole page. On reboot the
       useState initializers read wp_session / wp_page from localStorage, so the
       user lands logged-in on their dashboard with freshly fetched data. */
    localStorage.setItem("wp_session", JSON.stringify(u));
    localStorage.setItem("wp_page", landingPage);
    localStorage.setItem("wp_session_ts", String(Date.now()));
    window.location.reload();
  };
  const handleLogout = useCallback(() => {
    localStorage.removeItem("wp_session");
    localStorage.removeItem("wp_page");
    localStorage.removeItem("wp_session_ts");
    setAuthToken(null);   // drop the API session token
    setUser(null); setRole(null); setPage("dashboard"); setReadIds(new Set());
  }, []);

  /* ── Auto-logout when the API reports the token is invalid/expired ── */
  useEffect(() => {
    const onAuthExpired = () => handleLogout();
    window.addEventListener("wp-auth-expired", onAuthExpired);
    return () => window.removeEventListener("wp-auth-expired", onAuthExpired);
  }, [handleLogout]);

  /* ── Security: auto-logout after 30 min of inactivity ── */
  const IDLE_TIMEOUT = 30 * 60 * 1000; // 30 minutes
  useEffect(() => {
    if (!user) return;
    let timer;
    const resetTimer = () => {
      clearTimeout(timer);
      timer = setTimeout(() => {
        console.log("[WorkPulse] Session expired due to inactivity");
        handleLogout();
      }, IDLE_TIMEOUT);
    };
    const events = ["mousedown", "keydown", "scroll", "touchstart"];
    events.forEach(e => window.addEventListener(e, resetTimer));
    resetTimer();
    return () => {
      clearTimeout(timer);
      events.forEach(e => window.removeEventListener(e, resetTimer));
    };
  }, [user, handleLogout]);

  /* ── Security: validate session + refresh stale data on tab focus ── */
  useEffect(() => {
    if (!user) return;
    const onFocus = () => {
      try {
        const stored = JSON.parse(localStorage.getItem("wp_session") || "null");
        if (!stored || stored.id !== user.id) { handleLogout(); return; }
      } catch (_) { handleLogout(); return; }
      /* Refresh data if it's been more than 2 minutes since last fetch */
      if (Date.now() - lastRefreshAt.current > 2 * 60 * 1000) refreshData();
    };
    window.addEventListener("focus", onFocus);
    return () => window.removeEventListener("focus", onFocus);
  }, [user, handleLogout, refreshData]);

  /* Persist page navigation so refresh lands on the same page */
  const handleSetPage = p => { localStorage.setItem("wp_page", p); setPage(p); refreshData(); };

  if (!user) return <LoginPage onLogin={handleLogin} users={users} />;

  const meta = PAGE_META[page] || PAGE_META.dashboard;

  const renderPage = () => {
    switch (page) {
      case "dashboard":
        if (role === "admin") return <AdminDashboard user={user} reports={reports} users={users} />;
        if (role === "lead")  return <LeadDashboard user={user} reports={reports} users={users} addReport={addReport} editReport={editReport} />;
        return <EmployeeDashboard user={user} reports={reports} addReport={addReport} editReport={editReport} />;
      case "employees":    return <EmployeesPage user={user} role={role} users={users} setUsers={setUsers} setPage={handleSetPage} />;
      case "myteam":       return <EmployeesPage user={user} role={role} users={users} setUsers={setUsers} setPage={handleSetPage} />;
      case "teams":        return <TeamsPage reports={reports} users={users} setUsers={setUsers} role={role} />;
      case "reports":      return <OrgReportsPage reports={reports} users={users} csvRows={csvRows} onDownloadCSV={handleDownloadCSV} onClearCSV={handleClearCSV} />;
      case "teamreports":  return <TeamReportsPage user={user} reports={reports} users={users} />;
      case "myreports":    return <MyReportsPage user={user} reports={reports} users={users} editReport={editReport} />;
      case "logtime":      return <LogTimePage user={user} users={users} addReport={addReport} />;
      case "analytics":    return <AnalyticsPage role={role} user={user} reports={reports} users={users} />;
      case "profile":      return <ProfilePage user={user} role={role} users={users} setUsers={setUsers} setUser={setUser} />;
      case "settings":     return <SettingsPage user={user} role={role} users={users} setUsers={setUsers} setUser={setUser} />;
      case "createuser":   return <CreateUserPage role={role} user={user} users={users} setUsers={setUsers} setPage={handleSetPage} />;
      case "manageusers":  return <ManageUsersPage role={role} user={user} users={users} setUsers={setUsers} setPage={handleSetPage} reports={reports} />;
      default:
        if (role === "admin") return <AdminDashboard user={user} reports={reports} users={users} />;
        if (role === "lead")  return <LeadDashboard user={user} reports={reports} users={users} addReport={addReport} editReport={editReport} />;
        return <EmployeeDashboard user={user} reports={reports} addReport={addReport} editReport={editReport} />;
    }
  };

  return (
    <div style={{ display: "flex", width: "100vw", minHeight: "100vh", background: "transparent", fontFamily: "'DM Sans', system-ui, sans-serif", color: "#0A0A0A", overflow: "hidden", position: "relative" }}>
      <style>{`
        *,*::before,*::after { box-sizing: border-box; margin: 0; padding: 0; }
        html, body, #root { width: 100%; height: 100%; margin: 0; padding: 0; overflow-x: hidden; background: #F5F1EC; }
        body { background: #F5F1EC; color: #1E1A16; }
        ::-webkit-scrollbar { width: 4px; height: 4px; }
        ::-webkit-scrollbar-track { background: #EDE8E2; }
        ::-webkit-scrollbar-thumb { background: #C8BEB5; border-radius: 4px; }
        input,select,textarea,button { font-family: inherit; }
        button { cursor: pointer; }
        input[type="date"] { color-scheme: light; color: #0A0A0A; }
        ::-webkit-calendar-picker-indicator { filter: brightness(0); opacity: 0.7; cursor: pointer; }
      `}</style>
      <Sidebar role={role} page={page} setPage={handleSetPage} collapsed={collapsed} setCollapsed={setCollapsed} user={user} onLogout={handleLogout} />
      <div style={{ flex: 1, display: "flex", flexDirection: "column", minWidth: 0, height: "100vh", overflow: "hidden", position: "relative", zIndex: 1 }}>
        <Topbar title={meta.title} subtitle={meta.subtitle} user={user} role={role} notifications={notifications} onMarkRead={markRead} onMarkAllRead={markAllRead} scrolled={mainScrolled} />
        <main onScroll={e => setMainScrolled(e.currentTarget.scrollTop > 8)} style={{ flex: 1, overflowY: "auto", background: "transparent" }}>
          <div key={page} style={{ animation: "wpFadeIn .3s ease both" }}>
            {renderPage()}
          </div>
        </main>
      </div>
      {toast && (
        <div style={{ position: "fixed", bottom: 20, right: 20, padding: "11px 18px", borderRadius: 10, border: "1px solid", fontSize: 11, fontWeight: 600, zIndex: 999, fontFamily: MONO, color: toast.type === "error" ? "#FEE2E2" : "#DCFCE7", background: toast.type === "error" ? "#4C1D1D" : "#14532D", borderColor: toast.type === "error" ? C.red : C.green, boxShadow: `0 10px 30px -6px ${toast.type === "error" ? C.red : C.green}66, 0 8px 24px rgba(0,0,0,.4)`, animation: "wpFadeInUp .4s cubic-bezier(.34,1.56,.64,1)" }}>
          {toast.type === "error" ? "⚠️" : "✅"} {toast.msg}
        </div>
      )}
    </div>
  );
}
