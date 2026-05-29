import { useState, useEffect, useRef, useMemo, useCallback } from "react";
import { LineChart, Line, BarChart, Bar, PieChart, Pie, Cell, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer } from "recharts";
import * as XLSX from "xlsx";

/* ─── TOKENS ──────────────────────────────────────────────── */
const C = {
  bg: "#F8F5F0", sidebar: "#F0EBE3", card: "#FFFFFF", cardHov: "#FDF9F5",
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

/* ─── LIVE DATES (always uses the real current date) ─────── */
const _today       = new Date();
const _pad         = n => String(n).padStart(2, "0");
const _fmt         = d => `${d.getFullYear()}-${_pad(d.getMonth()+1)}-${_pad(d.getDate())}`;
const _yesterday   = new Date(_today); _yesterday.setDate(_today.getDate() - 1);
const _twodago     = new Date(_today); _twodago.setDate(_today.getDate() - 2);
const DEMO_TODAY     = _fmt(_today);
const DEMO_YESTERDAY = _fmt(_yesterday);
const DEMO_2DAGO     = _fmt(_twodago);

/* ─── STATIC DATA ─────────────────────────────────────────── */
const LEADS = [
  { id: "l1", name: "Amit Yadav",   email: "amit@workpulse.io",  team: "Engineering", avatar: "AY", color: "#3B82F6" },
  { id: "l2", name: "Priya Sharma", email: "priya@workpulse.io", team: "Design",       avatar: "PS", color: "#EC4899" },
  { id: "l3", name: "Rahul Verma",  email: "rahul@workpulse.io", team: "QA",           avatar: "RV", color: "#10B981" },
];
const EMPLOYEES = [
  { id: "e1",  name: "Devam Shah",    email: "devam@workpulse.io",   lead: "l1", leadId: "l1", team: "Engineering", pos: "Frontend Dev",      avatar: "DS", status: "active"   },
  { id: "e2",  name: "Aryan Patel",   email: "aryan@workpulse.io",   lead: "l1", leadId: "l1", team: "Engineering", pos: "Backend Dev",       avatar: "AP", status: "active"   },
  { id: "e3",  name: "Saurabh Jain",  email: "saurabh@workpulse.io", lead: "l1", leadId: "l1", team: "Engineering", pos: "Sr. Developer",     avatar: "SJ", status: "active"   },
  { id: "e4",  name: "Mayur Raj",     email: "mayur@workpulse.io",   lead: "l1", leadId: "l1", team: "Engineering", pos: "DevOps Engineer",   avatar: "MR", status: "inactive" },
  { id: "e5",  name: "Sneha Gupta",   email: "sneha@workpulse.io",   lead: "l2", leadId: "l2", team: "Design",       pos: "UI Designer",       avatar: "SG", status: "active"   },
  { id: "e6",  name: "Riya Mehta",    email: "riya@workpulse.io",    lead: "l2", leadId: "l2", team: "Design",       pos: "UX Researcher",     avatar: "RM", status: "active"   },
  { id: "e7",  name: "Kiran Nair",    email: "kiran@workpulse.io",   lead: "l2", leadId: "l2", team: "Design",       pos: "Graphic Designer",  avatar: "KN", status: "active"   },
  { id: "e8",  name: "Vivek Tiwari",  email: "vivek@workpulse.io",   lead: "l3", leadId: "l3", team: "QA",           pos: "QA Engineer",       avatar: "VT", status: "active"   },
  { id: "e9",  name: "Pooja Singh",   email: "pooja@workpulse.io",   lead: "l3", leadId: "l3", team: "QA",           pos: "QA Analyst",        avatar: "PS", status: "active"   },
  { id: "e10", name: "Nikhil Sharma", email: "nikhil@workpulse.io",  lead: "l3", leadId: "l3", team: "QA",           pos: "Sr. QA Engineer",   avatar: "NS", status: "inactive" },
];
const TASK_OPTS = ["New Development", "Support", "Maintenance", "Research", "Meeting"];
const LOC_OPTS  = ["Asia", "US", "UK", "Germany"];
/* ─── Extended location options for Log Time form ─────────── */
const LOG_LOC_OPTS = ["Asia", "US", "UK", "Germany", "IW", "MFS"];
const TEAM_OPTS = ["Engineering", "Design", "QA", "Product"];
const FL = { Asia: "🌏", US: "🇺🇸", UK: "🇬🇧", Germany: "🇩🇪", IW: "🔹", MFS: "🔸" };
const TICO = { "New Development": "⚡", Support: "🛟", Maintenance: "🔧", Research: "🔍", Meeting: "🗣" };

const INITIAL_REPORTS = []; // No pre-seeded demo data — all reports come from real submissions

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

/* ─── SQL DATABASE STORAGE (via Express + MSSQL server) ─── */
/*
  All data is persisted to Microsoft SQL Server through a lightweight
  Express server (server.cjs) running on port 3001.

  Run the server first:  node server.cjs
  Then start React:      npm start

  Tables created automatically on first run:
    • WorkPulse_TimeLog  — every Log Time submission
    • WorkPulse_Users    — all user accounts (auto-synced)
*/
const API_BASE = "https://workpulse.vglgroup.com/api";

/* ─── TIMELOG API ──────────────────────────────────────────── */

/* Load all timelog rows from SQL and reconstruct report objects */
async function dbLoadReports(allUsers) {
  try {
    const res = await fetch(`${API_BASE}/timelog`);
    if (!res.ok) return [];
    const { rows } = await res.json();
    if (!rows || rows.length === 0) return [];

    return rows.map((row, idx) => {
      const cleanEmail = (row.Email_ID || "").toLowerCase().trim();
      const userRec    = allUsers.find(u => (u.email || "").toLowerCase() === cleanEmail);

      /* mssql returns DATE columns as JS Date objects — format to YYYY-MM-DD */
      const dateStr = row.Date
        ? (row.Date instanceof Date ? row.Date : new Date(row.Date)).toISOString().slice(0, 10)
        : "";

      /* mssql returns DATETIME2 columns as JS Date objects — format to ISO string */
      const submittedStr = row.Submitted_At
        ? (row.Submitted_At instanceof Date ? row.Submitted_At : new Date(row.Submitted_At)).toISOString()
        : "";

      return {
        id:          `db_${row.ID}_${idx}`,
        dbId:        row.ID,               // integer PK — used for UPDATE / DELETE
        userId:      userRec?.id      || cleanEmail || `unknown_${idx}`,
        userRole:    userRec?.role    || "employee",
        leadId:      userRec?.leadId  || "",
        name:        row.Name         || "",
        email:       cleanEmail,
        date:        dateStr,
        location:    row.Location     || "",
        minutes:     parseInt(row.Minutes_Worked) || 0,
        project:     row.Project_Name || "",
        task:        row.Task_Type    || "",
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

/* Insert one report row — Submitted_At is auto-stamped by the DB.
   Returns { ok, dbId, count } so the caller can store the integer PK. */
async function dbAddReport(entry) {
  const res = await fetch(`${API_BASE}/timelog/add`, {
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

/* Update editable fields — matched by the integer PK (report.dbId) */
async function dbUpdateReport(report, updatedData) {
  if (!report.dbId) { console.warn("[WorkPulse] dbUpdateReport: no dbId on report"); return; }
  try {
    const merged = { ...report, ...updatedData };
    await fetch(`${API_BASE}/timelog/update`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        id:          report.dbId,
        location:    merged.location    || "",
        minutes:     parseInt(merged.minutes) || 0,
        project:     merged.project     || "",
        task:        merged.task        || "",
        destination: merged.destination || merged.location || "",
        description: merged.description || "",
        date:        merged.date        || "",
      }),
    });
  } catch (err) { console.warn("[WorkPulse] DB update report failed:", err); }
}

/* Delete one row — matched by the integer PK (report.dbId) */
async function dbDeleteReport(report) {
  if (!report.dbId) { console.warn("[WorkPulse] dbDeleteReport: no dbId on report"); return; }
  try {
    await fetch(`${API_BASE}/timelog/delete`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ id: report.dbId }),
    });
  } catch (err) { console.warn("[WorkPulse] DB delete report failed:", err); }
}

/* Get total row count */
async function dbGetRowCount() {
  try {
    const res = await fetch(`${API_BASE}/timelog/count`);
    const { count } = await res.json();
    return count || 0;
  } catch (_) { return 0; }
}

/* Trigger CSV download from SQL export endpoint */
async function dbDownloadCSV() {
  try {
    const res  = await fetch(`${API_BASE}/timelog/export-csv`);
    const blob = await res.blob();
    const url  = URL.createObjectURL(blob);
    const a    = Object.assign(document.createElement("a"), {
      href: url, download: `WorkPulse_TimeLog_${new Date().toISOString().slice(0, 10)}.csv`,
    });
    document.body.appendChild(a); a.click(); document.body.removeChild(a); URL.revokeObjectURL(url);
  } catch (err) { console.warn("[WorkPulse] DB export CSV failed:", err); }
}

/* Delete all timelog rows */
async function dbClearTimelog() {
  try {
    await fetch(`${API_BASE}/timelog/clear`, { method: "POST", headers: { "Content-Type": "application/json" } });
  } catch (_) {}
}

/* ─── USERS API ────────────────────────────────────────────── */

/* Load all users from SQL and map DB columns → app object shape */
async function dbLoadUsers() {
  try {
    const res = await fetch(`${API_BASE}/users`);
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
      /* Created_At is DATETIME2 — mssql returns a Date object */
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
   Password is NEVER sent — the server ignores it on UPDATE anyway,
   but we strip it here as an explicit safety measure.             */
async function dbSyncUsers(users) {
  try {
    const safeUsers = users.map(({ password: _pw, ...rest }) => rest);
    await fetch(`${API_BASE}/users/sync`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ users: safeUsers }),
    });
  } catch (err) { console.warn("[WorkPulse] DB sync users failed:", err); }
}

/* Rename a team across all users in the DB */
async function dbRenameTeam(oldName, newName, leadId) {
  try {
    const res = await fetch(`${API_BASE}/teams/rename`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ oldName, newName, leadId }),
    });
    if (!res.ok) {
      if (res.status === 404) {
        throw new Error("Server not updated — please restart server.cjs and try again.");
      }
      const body = await res.json().catch(() => ({}));
      throw new Error(body.error || `Server error (${res.status})`);
    }
    return res.json(); // { ok, updated }
  } catch (err) {
    if (err.name === "TypeError" && err.message.includes("fetch")) {
      throw new Error("Cannot reach server — is server.cjs running on port 3001?");
    }
    console.warn("[WorkPulse] DB rename team failed:", err);
    throw err;
  }
}

/* Create a single new user — password is hashed server-side */
async function dbAddUser(userData) {
  const res = await fetch(`${API_BASE}/users/add`, {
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

/* Update a user's password server-side (bcrypt hashed) */
async function dbUpdatePassword(id, newPassword) {
  try {
    await fetch(`${API_BASE}/users/update-password`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ id, newPassword }),
    });
  } catch (err) { console.warn("[WorkPulse] DB update-password failed:", err); }
}

/* Server-side login — validates against bcrypt hash in DB */
async function dbServerLogin(email, password) {
  const res = await fetch(`${API_BASE}/auth/login`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ email, password }),
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error(body.error || "Invalid email or password");
  }
  return res.json(); // { ok, user }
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

/* ─── HELPERS ─────────────────────────────────────────────── */
const fmtDate = d => { const s = (typeof d === "string" && d.includes("-")) ? d : new Date(d).toISOString().slice(0,10); const [y,m,dd] = s.split("-"); return `${dd}/${m}/${y}`; };
const fmtDay  = d => { const wd = new Date(d + "T00:00:00").toLocaleDateString("en-US", { weekday: "long" }); const [y,m,dd] = d.split("-"); return `${wd}, ${dd}/${m}/${y}`; };
const getInitials = n => n.trim().split(/\s+/).map(w => w[0]).join("").toUpperCase().slice(0, 2);

function filterByDate(reports, filter, customFrom, customTo) {
  // Helper: safely get a trimmed date string (returns "" for null/undefined)
  const safeDate = d => (d ? String(d).trim() : "");
  if (filter === "today")
    return reports.filter(r => safeDate(r.date) === DEMO_TODAY);
  if (filter === "week") {
    const d = new Date(_today); d.setDate(_today.getDate() - 6);
    const from = _fmt(d);
    return reports.filter(r => { const rd = safeDate(r.date); return rd >= from && rd <= DEMO_TODAY; });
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

function generateNotifs(reports, users, role, currentUser) {
  const notifs = [];
  if (!currentUser) return notifs;
  if (role === "lead") {
    const myLeadId = currentUser.leadId;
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

/* ─── UI PRIMITIVES ──────────────────────────────────────── */
function Avatar({ initials, index = 0, size = 32, radius = 8, style = {} }) {
  const [a, b] = AVC[index % AVC.length];
  return (
    <div style={{ width: size, height: size, borderRadius: radius, background: `linear-gradient(135deg,${a},${b})`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: size * 0.32, fontWeight: 700, color: "#fff", flexShrink: 0, ...style }}>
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
  const m = { admin: [C.amber, "👑 Admin"], lead: [C.accent, "👔 Lead"], employee: [C.green, "👤 Employee"] };
  const [c, l] = m[role] || [C.muted, role];
  return <Badge label={l} color={c} />;
}

/* ─── STAT CARD ──────────────────────────────────────────── */
function StatCard({ icon, label, value, sub, color, trend, delay = "" }) {
  const [hovered, setHovered] = useState(false);
  return (
    <div
      onMouseEnter={() => setHovered(true)}
      onMouseLeave={() => setHovered(false)}
      style={{ background: hovered ? C.cardHov : C.card, border: `1px solid ${hovered ? color + "40" : C.border}`, borderRadius: 14, padding: "20px 22px", position: "relative", overflow: "hidden", transition: "all .2s" }}
    >
      <div style={{ position: "absolute", top: -18, right: -18, width: 90, height: 90, borderRadius: "50%", background: `${color}10` }} />
      <div style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", marginBottom: 14 }}>
        <div style={{ width: 42, height: 42, borderRadius: 11, background: `${color}18`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 19 }}>{icon}</div>
        {trend !== undefined && <span style={{ fontSize: 11, color: trend >= 0 ? C.green : C.red, background: trend >= 0 ? `${C.green}15` : `${C.red}15`, padding: "3px 8px", borderRadius: 20, fontFamily: MONO, fontWeight: 600 }}>{trend >= 0 ? "↑" : "↓"}{Math.abs(trend)}%</span>}
      </div>
      <div style={{ fontFamily: SYNE, fontSize: 28, fontWeight: 700, color: "#0A0A0A", marginBottom: 3 }}>{value}</div>
      <div style={{ fontSize: 13, fontWeight: 600, color: C.dim, marginBottom: 2 }}>{label}</div>
      {sub && <div style={{ fontSize: 11, color: C.muted, fontFamily: MONO }}>{sub}</div>}
      <div style={{ position: "absolute", bottom: 0, left: 0, right: 0, height: 2, background: `linear-gradient(90deg,${color},transparent)` }} />
    </div>
  );
}

/* ─── RECHARTS CUSTOM TOOLTIPS ───────────────────────────── */
const ChartTooltip = ({ active, payload, label }) => {
  if (!active || !payload?.length) return null;
  return (
    <div style={{ background: "#FFFFFF", border: `1px solid ${C.border}`, borderRadius: 7, padding: "8px 12px" }}>
      <p style={{ fontSize: 11, color: C.muted, fontFamily: MONO, marginBottom: 4 }}>{label}</p>
      {payload.map((p, i) => <p key={i} style={{ fontSize: 12, color: p.color || C.accent, fontFamily: MONO, fontWeight: 600 }}>{p.value}</p>)}
    </div>
  );
};

/* ─── DATE FILTER ─────────────────────────────────────────── */
function DateFilter({ filter, setFilter, customFrom, setCustomFrom, customTo, setCustomTo }) {
  return (
    <div style={{ display: "flex", gap: 7, alignItems: "center", flexWrap: "wrap" }}>
      {[["today","📅 Today"],["week","📆 Week"],["month","🗓 Month"],["all","All Time"],["custom","🔍 Custom"]].map(([k, l]) => (
        <button key={k} onClick={() => setFilter(k)}
          style={{ padding: "6px 13px", borderRadius: 7, border: `1px solid ${filter === k ? C.accent : C.border}`, background: filter === k ? "rgba(59,130,246,.15)" : "transparent", color: filter === k ? C.accent : C.muted, fontSize: 11, fontWeight: 600, cursor: "pointer", transition: "all .15s" }}>
          {l}
        </button>
      ))}
      {filter === "custom" && (
        <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
          <input type="date" value={customFrom} onChange={e => setCustomFrom(e.target.value)} max={DEMO_TODAY}
            style={{ padding: "5px 10px", borderRadius: 7, border: `1px solid ${C.accent}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 11, outline: "none", fontFamily: MONO }} />
          <span style={{ fontSize: 11, color: C.muted, fontFamily: MONO }}>→</span>
          <input type="date" value={customTo} onChange={e => setCustomTo(e.target.value)} max={DEMO_TODAY}
            style={{ padding: "5px 10px", borderRadius: 7, border: `1px solid ${C.accent}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 11, outline: "none", fontFamily: MONO }} />
        </div>
      )}
    </div>
  );
}

/* ─── LOG TIME FORM (UPDATED) ─────────────────────────────── */
/*
  Changes from original:
  - Header now shows "Log Time" title + user email (top right)
  - Added read-only Team Information field
  - Location changed from button grid to dropdown (with IW & MFS added)
  - Removed Start Time / End Time fields
  - Single "Minutes" input (manual entry only)
  - Field order: Team Info → Location → Project → Task → Minutes → Description → Submit
*/
function LogTimeForm({ user, addReport }) {
  // Resolve team info
  const lead = LEADS.find(l => l.id === user.leadId) || null;
  const teamName = user.team || lead?.team || "—";
  const leadName = lead ? lead.name : (user.role === "lead" ? user.name : "—");
  const teamInfoText = `Team: ${teamName}   |   Lead: ${leadName}`;

  const blank = { project: "", task: "", location: "", minutes: "", description: "", date: DEMO_TODAY };
  const [form, setForm] = useState(blank);
  const [done, setDone] = useState(false);

  const inp = { width: "100%", padding: "10px 13px", borderRadius: 8, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 13, outline: "none", boxSizing: "border-box" };
  const lbl = { fontSize: 10, fontWeight: 600, color: C.dim, display: "block", marginBottom: 5, fontFamily: MONO, letterSpacing: ".05em" };

  const [formErr, setFormErr] = useState("");

  const submit = () => {
    // Validate required fields
    if (!form.location) { setFormErr("Please select a location."); return; }
    if (!form.task)     { setFormErr("Please select a task type."); return; }
    const mins = parseInt(form.minutes);
    if (!form.minutes || isNaN(mins) || mins < 1 || mins > 1440) {
      setFormErr("Please enter minutes between 1 and 1440."); return;
    }
    setFormErr("");
    if (addReport) {
      addReport({
        userId:   user.id,
        userRole: user.role,
        leadId:   user.leadId || user.id,
        name:     user.name   || "",
        email:    user.email  || "",
        date:     form.date   || DEMO_TODAY,
        project:  form.project,
        task:     form.task,
        location: form.location,
        startTime: "09:00",
        endTime:   "17:00",
        minutes:   mins,
        description: form.description || "Work logged"
      });
    }
    setDone(true);
    setTimeout(() => { setDone(false); setForm(blank); }, 1600);
  };

  return (
    <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 16, overflow: "hidden" }}>
      {/* Header: "Log Time" + user email */}
      <div style={{ padding: "14px 20px", borderBottom: `1px solid ${C.border}`, background: "linear-gradient(135deg,rgba(59,130,246,.08),rgba(99,102,241,.05))", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A" }}>⏱ Log Time</div>
        <div style={{ textAlign: "right" }}>
          <div style={{ fontSize: 11, fontWeight: 600, color: C.dim, fontFamily: MONO }}>{user?.email || "—"}</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{fmtDate(form.date)}</div>
        </div>
      </div>

      <div style={{ padding: "18px 20px", display: "flex", flexDirection: "column", gap: 14 }}>

        {/* Row 1 — Team Information (wide) + Date (narrow) */}
        <div style={{ display: "grid", gridTemplateColumns: "3fr 2fr", gap: 12, alignItems: "start" }}>
          <div style={{ display: "flex", flexDirection: "column" }}>
            <label style={lbl}>TEAM INFORMATION</label>
            <div style={{ padding: "10px 13px", borderRadius: 8, border: `1px solid ${C.border}`, background: "#F5F1EC", color: C.dim, fontSize: 12, boxSizing: "border-box", fontFamily: MONO, cursor: "not-allowed", letterSpacing: ".02em", height: 42, display: "flex", alignItems: "center", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
              {teamInfoText}
            </div>
          </div>
          <div style={{ display: "flex", flexDirection: "column" }}>
            <label style={lbl}>DATE</label>
            <input
              type="date"
              value={form.date}
              onChange={e => setForm(f => ({ ...f, date: e.target.value }))}
              style={{ ...inp, fontFamily: MONO, cursor: "pointer", color: "#0A0A0A", height: 42, boxSizing: "border-box" }}
            />
          </div>
        </div>

        {/* Row 2 — Location (wide) + Task Type (narrow) */}
        <div style={{ display: "grid", gridTemplateColumns: "3fr 2fr", gap: 12, alignItems: "start" }}>
          <div style={{ display: "flex", flexDirection: "column" }}>
            <label style={lbl}>LOCATION</label>
            <select
              value={form.location}
              onChange={e => setForm(f => ({ ...f, location: e.target.value }))}
              style={{ ...inp, cursor: "pointer", appearance: "none", WebkitAppearance: "none", height: 42, boxSizing: "border-box" }}
            >
              <option value="">Select location...</option>
              {LOG_LOC_OPTS.map(loc => (
                <option key={loc} value={loc}>{loc}</option>
              ))}
            </select>
          </div>
          <div style={{ display: "flex", flexDirection: "column" }}>
            <label style={lbl}>TASK TYPE</label>
            <select
              value={form.task}
              onChange={e => setForm(f => ({ ...f, task: e.target.value }))}
              style={{ ...inp, cursor: "pointer", appearance: "none", WebkitAppearance: "none", height: 42, boxSizing: "border-box" }}
            >
              <option value="">Select task type...</option>
              {TASK_OPTS.map(t => (
                <option key={t} value={t}>{TICO[t] || "📌"} {t}</option>
              ))}
            </select>
          </div>
        </div>

        {/* Row 3 — Project (wide) + Minutes (narrow) */}
        <div style={{ display: "grid", gridTemplateColumns: "3fr 2fr", gap: 12, alignItems: "start" }}>
          <div style={{ display: "flex", flexDirection: "column" }}>
            <label style={lbl}>PROJECT <span style={{ color: C.muted, fontWeight: 400 }}>(optional)</span></label>
            <input type="text" placeholder="e.g. Platform Migration..." value={form.project} onChange={e => setForm(f => ({ ...f, project: e.target.value }))} style={{ ...inp, height: 42, boxSizing: "border-box" }} />
          </div>
          <div style={{ display: "flex", flexDirection: "column" }}>
            <label style={lbl}>MINUTES <span style={{ color: C.muted, fontWeight: 400 }}>(max 1440)</span></label>
            <input
              type="number"
              placeholder="0 – 1440"
              value={form.minutes}
              min="1"
              max="1440"
              onChange={e => {
                const val = e.target.value;
                if (val === "" || (parseInt(val) >= 1 && parseInt(val) <= 1440)) setForm(f => ({ ...f, minutes: val }));
              }}
              style={{ ...inp, color: form.minutes ? (parseInt(form.minutes) > 1440 ? C.red : C.green) : "#0A0A0A", height: 42, boxSizing: "border-box" }}
            />
          </div>
        </div>

        {/* Row 4 — Description (full width) */}
        <div>
          <label style={lbl}>DESCRIPTION</label>
          <textarea rows={3} placeholder="What did you work on?" value={form.description} onChange={e => setForm(f => ({ ...f, description: e.target.value }))} style={{ ...inp, resize: "vertical", lineHeight: 1.5 }} />
        </div>

        {/* Submit */}
        {formErr && (
          <div style={{ padding: "8px 12px", borderRadius: 7, background: "rgba(239,68,68,.08)", border: `1px solid ${C.red}30`, fontSize: 11, color: C.red, fontFamily: MONO }}>
            ⚠️ {formErr}
          </div>
        )}
        <button onClick={submit} disabled={done}
          style={{ padding: "12px", borderRadius: 9, border: "none", background: done ? C.green : GRAD_ACC, color: "#fff", fontSize: 13, fontWeight: 700, fontFamily: SYNE, cursor: "pointer", transition: "all .3s", display: "flex", alignItems: "center", justifyContent: "center", gap: 7 }}>
          {done ? "✅  Logged Successfully!" : "→  Submit Report"}
        </button>
      </div>
    </div>
  );
}

/* ─── REPORTS TABLE ──────────────────────────────────────── */
function ReportsTable({ reports, users = [], title = "📋 Work Reports", showReporter = true, onEdit }) {
  const rows = useMemo(() => reports
    .sort((a, b) => b.date.localeCompare(a.date))
  , [reports]);

  return (
    <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, overflow: "hidden" }}>
      <div style={{ padding: "12px 18px", borderBottom: `1px solid ${C.border}`, display: "flex", gap: 10, alignItems: "center" }}>
        <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", flex: 1 }}>{title}</div>
        <span style={{ fontSize: 11, color: C.muted, fontFamily: MONO }}>{rows.length} entries</span>
      </div>
      <div style={{ overflowX: "auto", maxHeight: 400, overflowY: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse" }}>
          <thead style={{ position: "sticky", top: 0, zIndex: 2 }}>
            <tr style={{ background: "#F5F1EC" }}>
              {["Date", showReporter && "Reporter", "Project", "Task", "Location", "Min", onEdit && ""].filter(Boolean).map(h => (
                <th key={h} style={{ padding: "8px 12px", textAlign: "left", fontSize: 10, fontWeight: 600, color: C.muted, fontFamily: MONO, letterSpacing: ".05em", whiteSpace: "nowrap" }}>{h.toUpperCase()}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {rows.map((r, i) => {
              const person = users.find(u => u.id === r.userId) || EMPLOYEES.find(e => e.id === r.userId);
              return (
                <tr key={r.id} style={{ borderTop: `1px solid ${C.border}` }}>
                  <td style={{ padding: "9px 12px", fontSize: 11, color: C.muted, fontFamily: MONO, whiteSpace: "nowrap" }}>{fmtDate(r.date)}</td>
                  {showReporter && <td style={{ padding: "9px 12px" }}>
                    {person && <div style={{ display: "flex", alignItems: "center", gap: 7 }}>
                      <Avatar initials={person.avatar || getInitials(person.name)} index={i} size={24} radius={6} />
                      <div>
                        <div style={{ fontSize: 11, fontWeight: 600, color: "#0A0A0A" }}>{person.name}</div>
                        <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, textTransform: "capitalize" }}>{r.userRole}</div>
                      </div>
                    </div>}
                  </td>}
                  <td style={{ padding: "9px 12px", fontSize: 11, color: C.dim, maxWidth: 130, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{r.project || "—"}</td>
                  <td style={{ padding: "9px 12px" }}><span style={{ fontSize: 10, padding: "2px 7px", borderRadius: 5, background: "#1E293B", color: C.dim, fontFamily: MONO }}>{r.task || "—"}</span></td>
                  <td style={{ padding: "9px 12px", fontSize: 11, color: C.muted }}>{r.location}</td>
                  <td style={{ padding: "9px 12px", fontSize: 11, fontWeight: 600, color: C.dim, fontFamily: MONO }}>{r.minutes}m</td>
                  {onEdit && (
                    <td style={{ padding: "9px 12px" }}>
                      <button onClick={() => onEdit(r)} style={{ padding: "3px 9px", borderRadius: 5, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 10, cursor: "pointer", fontFamily: MONO }}>✏️ Edit</button>
                    </td>
                  )}
                </tr>
              );
            })}
            {rows.length === 0 && <tr><td colSpan="8" style={{ padding: "32px", textAlign: "center", color: C.muted, fontSize: 12 }}>No reports found for this period</td></tr>}
          </tbody>
        </table>
      </div>
    </div>
  );
}

/* ─── MISSING TRACKER ────────────────────────────────────── */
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
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A" }}>📊 Report Status — {dateLabel}</div>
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
                >↺ Today</button>
              )}
            </div>
          )}
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
          <span style={{ fontSize: 11, padding: "3px 9px", borderRadius: 12, background: `${C.green}15`, color: C.green, fontFamily: MONO, border: `1px solid ${C.green}25` }}>✓ {present.length} submitted</span>
          <span style={{ fontSize: 11, padding: "3px 9px", borderRadius: 12, background: `${C.red}15`, color: C.red, fontFamily: MONO, border: `1px solid ${C.red}25` }}>⚠ {missing.length} missing</span>
          <select value={sortMode} onChange={e => setSortMode(e.target.value)}
            style={{ padding: "4px 9px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: C.dim, fontSize: 10, outline: "none", fontFamily: MONO, cursor: "pointer" }}>
            <option value="recent">🕐 By Recent</option>
            <option value="time">⏱ By Time</option>
          </select>
        </div>
      </div>
      <div style={{ padding: "12px 18px", display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
        {sortedEmps.map((e, i) => {
          const has = submitted.has(e.id);
          return (
            <div key={e.id} style={{ display: "flex", alignItems: "center", gap: 9, padding: "9px 12px", borderRadius: 9, border: `1px solid ${has ? C.green + "30" : C.red + "30"}`, background: has ? `${C.green}06` : `${C.red}06` }}>
              <Avatar initials={e.avatar} index={i} size={28} radius={7} />
              <div style={{ flex: 1, minWidth: 0 }}>
                <div style={{ fontSize: 12, fontWeight: 600, color: "#0A0A0A", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{e.name}</div>
                <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{e.pos}</div>
              </div>
              <span style={{ fontSize: 12, flexShrink: 0 }}>{has ? "✅" : "❌"}</span>
            </div>
          );
        })}
        {emps.length === 0 && <div style={{ gridColumn: "1/-1", textAlign: "center", padding: "20px", color: C.muted, fontSize: 12 }}>No employees in this team</div>}
      </div>
    </div>
  );
}

/* ─── LEAD CARD ──────────────────────────────────────────── */
function LeadCard({ lead, reports }) {
  const [hovered, setHovered] = useState(false);
  const teamEmps = EMPLOYEES.filter(e => e.lead === lead.id);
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
          <span>👥 {teamEmps.length} members</span>
          <span style={{ color: pct === 100 ? C.green : C.amber }}>📋 {reported}/{teamEmps.length} today</span>
        </div>
        <div style={{ height: 4, background: C.border, borderRadius: 2 }}>
          <div style={{ height: "100%", width: `${pct}%`, background: `linear-gradient(90deg,${lead.color},${lead.color}99)`, borderRadius: 2, transition: "width .5s" }} />
        </div>
        <div style={{ textAlign: "right", fontSize: 9, color: C.muted, fontFamily: MONO, marginTop: 3 }}>{pct}% reported today</div>
      </div>
    </div>
  );
}

/* ─── EMP TABLE ──────────────────────────────────────────── */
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
        <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", flex: 1 }}>👥 Employee Directory</div>
        <input type="text" placeholder="🔍 Search..." value={q} onChange={e => { setQ(e.target.value); setPg(1); }} style={{ ...inputS, width: 200 }} />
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
              const lead = leads.find(l => l.id === emp.lead);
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
                        <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{emp.email}</div>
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

/* ─── ADMIN DASHBOARD ─────────────────────────────────────── */
function AdminDashboard({ user, reports, users }) {
  const todayReports = reports.filter(r => r.date === DEMO_TODAY);
  const todayReporterIds = new Set(todayReports.map(r => r.userId));
  const allEmployees = users.filter(u => u.role === "employee");
  const reportedEmpCount = allEmployees.filter(e => todayReporterIds.has(e.id)).length;
  const totalMinsToday = todayReports.reduce((s, r) => s + r.minutes, 0);

  /* ── Dynamic current Mon-Sun week dates ── */
  const weekStart = new Date(_today);
  const dow = _today.getDay(); // 0=Sun..6=Sat
  weekStart.setDate(_today.getDate() - (dow === 0 ? 6 : dow - 1));
  const weekDates  = Array.from({ length: 7 }, (_, i) => { const d = new Date(weekStart); d.setDate(weekStart.getDate() + i); return _fmt(d); });
  const weekLabels = ["Mon","Tue","Wed","Thu","Fri","Sat","Sun"];
  const weekData = weekLabels.map((label, i) => ({ day: label, reports: reports.filter(r => r.date === weekDates[i]).length }));

  /* ── Team Distribution from live users state ── */
  const allTeams = [...new Set(allEmployees.map(u => u.team).filter(Boolean))].sort();
  const teamData = allTeams.map(team => ({ name: team, value: allEmployees.filter(u => u.team === team).length }));

  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 20 }}>
      <div style={{ background: "linear-gradient(135deg,rgba(245,158,11,.1),rgba(239,68,68,.07))", border: `1px solid ${C.border}`, borderRadius: 14, padding: "20px 26px", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 21, fontWeight: 700, color: "#0A0A0A" }}>Good morning, {user.name.split(" ")[0]}! 👋</div>
          <div style={{ fontSize: 13, color: C.muted, marginTop: 4 }}>Here's your complete organizational overview for {fmtDay(DEMO_TODAY)}.</div>
        </div>
        <div style={{ fontSize: 52 }}>👑</div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 14 }}>
        <StatCard icon="👔" label="Team Leads"      value={users.filter(u => u.role === "lead").length}     sub="Active leads"           color={C.accent}  trend={0} />
        <StatCard icon="👥" label="Total Employees" value={allEmployees.length}                              sub="Across all teams"       color={C.accent2} trend={12} />
        <StatCard icon="📋" label="Reports Today"   value={`${reportedEmpCount}/${allEmployees.length}`}    sub="Employees submitted"    color={C.amber} />
        <StatCard icon="⏱"  label="Hours Today"    value={`${Math.round(totalMinsToday / 60)}h`}           sub="Org-wide logged"        color={C.cyan} />
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr", gap: 16 }}>
        <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, padding: "16px 18px" }}>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>📈 Daily Report Activity</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 12 }}>Reports submitted per day — this week</div>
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
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>🏢 Team Distribution</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 10 }}>Employees per team</div>
          <ResponsiveContainer width="100%" height={210}>
            <PieChart>
              <Pie data={teamData} cx="50%" cy="42%" innerRadius={48} outerRadius={72} dataKey="value">
                {teamData.map((_, i) => <Cell key={i} fill={AVC[i % AVC.length][0]} />)}
              </Pie>
              <Tooltip content={<ChartTooltip />} />
              <Legend iconType="circle" iconSize={8} verticalAlign="bottom" align="center" wrapperStyle={{ paddingTop: 12, fontSize: 11 }} formatter={v => <span style={{ color: C.dim, fontSize: 11 }}>{v}</span>} />
            </PieChart>
          </ResponsiveContainer>
        </div>
      </div>

      <div>
        <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 12 }}>👔 Organisation Hierarchy</div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 14 }}>
          {LEADS.map(l => <LeadCard key={l.id} lead={l} reports={reports} />)}
        </div>
      </div>

      <ReportsTable reports={todayReports} users={INITIAL_USERS} title="📋 Today's Submissions" showReporter={true} />
    </div>
  );
}

/* ─── LEAD DASHBOARD (UPDATED) ─────────────────────────────
   Changes:
   - LogTimeForm moved to top (highest priority, immediately after banner)
   - Removed LogTimeForm from the 2-column grid
   - Left grid panel (chart + team status) now spans full width
*/
function LeadDashboard({ user, reports, addReport, editReport }) {
  const leadId = user.leadId || "l1";
  const lead = LEADS.find(l => l.id === leadId) || LEADS[0];
  const myEmps = EMPLOYEES.filter(e => e.lead === leadId);
  const todayReports = reports.filter(r => r.leadId === leadId && r.date === DEMO_TODAY);
  const todayIds = new Set(todayReports.map(r => r.userId));
  const reportedCount = myEmps.filter(e => todayIds.has(e.id)).length;
  const totalMins = todayReports.reduce((s, r) => s + r.minutes, 0);
  const chartDates = ["05-13","05-14","05-15","05-16","05-17","05-18","05-19"];
  const weekData = ["Mon","Tue","Wed","Thu","Fri","Sat","Sun"].map((l, i) => ({ day: l, reports: reports.filter(r => r.leadId === leadId && r.date === `2026-${chartDates[i]}`).length }));

  /* Edit state for team reports table */
  const [editingReport, setEditingReport] = useState(null);
  const [editForm, setEditForm] = useState({});
  const inpE = { width: "100%", padding: "7px 10px", borderRadius: 6, border: `1px solid ${C.border}`, background: "#F8F5F0", color: "#0A0A0A", fontSize: 11, outline: "none", boxSizing: "border-box" };

  const startEdit = (r) => {
    setEditingReport(r);
    setEditForm({ project: r.project || "", task: r.task || "", location: r.location || "", minutes: String(r.minutes || ""), description: r.description || "" });
  };
  const saveEdit = () => {
    if (editReport) editReport(editingReport.id, { project: editForm.project, task: editForm.task, location: editForm.location, minutes: parseInt(editForm.minutes) || 0, description: editForm.description });
    setEditingReport(null);
  };

  /* Edit state for lead's own submissions (My Recent Submissions section) */
  const [leadEditId, setLeadEditId] = useState(null);
  const [leadEditForm, setLeadEditForm] = useState({});
  const myOwnReports = useMemo(() => reports.filter(r => r.userId === user.id).sort((a, b) => b.date.localeCompare(a.date)), [reports, user.id]);

  const startLeadEdit = (r) => {
    setLeadEditId(r.id);
    setLeadEditForm({ project: r.project || "", task: r.task || "", location: r.location || "", minutes: String(r.minutes || ""), description: r.description || "", date: r.date || DEMO_TODAY });
  };
  const saveLeadEdit = (id) => {
    if (editReport) editReport(id, { project: leadEditForm.project, task: leadEditForm.task, location: leadEditForm.location, minutes: parseInt(leadEditForm.minutes) || 0, description: leadEditForm.description, date: leadEditForm.date });
    setLeadEditId(null);
  };

  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 20 }}>
      {/* Banner */}
      <div style={{ background: "linear-gradient(135deg,rgba(59,130,246,.12),rgba(99,102,241,.07))", border: `1px solid ${C.border}`, borderRadius: 14, padding: "20px 26px", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 21, fontWeight: 700, color: "#0A0A0A" }}>Welcome back, {user.name.split(" ")[0]}! 👋</div>
          <div style={{ fontSize: 13, color: C.muted, marginTop: 4 }}>{lead.team} Team Lead · {myEmps.length} members · {fmtDay(DEMO_TODAY)}</div>
        </div>
        <div style={{ fontSize: 52 }}>👔</div>
      </div>

      {/* Stats */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 14 }}>
        <StatCard icon="👥" label="Team Members"  value={myEmps.length}                       sub="Direct reports"    color={C.accent} trend={0} />
        <StatCard icon="📋" label="Reported Today" value={`${reportedCount}/${myEmps.length}`} sub="Submissions today" color={C.green}  trend={0} />
        <StatCard icon="⚠️" label="Missing Today"  value={myEmps.length - reportedCount}       sub="Not yet submitted" color={C.red}    trend={0} />
        <StatCard icon="⏱"  label="Team Hours"    value={`${Math.round(totalMins / 60)}h`}    sub="Logged today"      color={C.cyan}   trend={0} />
      </div>

      {/* Team Activity chart + today's status — now full width (LogTimeForm removed from grid) */}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, padding: "16px 18px", display: "flex", flexDirection: "column", gap: 14 }}>
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>📈 Team Activity — This Week</div>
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
                      <span style={{ fontSize: 10, color: has ? C.green : C.amber, fontFamily: MONO }}>{has ? `✓ ${empTodayCount} entr${empTodayCount === 1 ? "y" : "ies"}` : "⏳ Pending"}</span>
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
      {editingReport && (
        <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.45)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 16 }} onClick={e => { if (e.target === e.currentTarget) setEditingReport(null); }}>
          <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, width: "100%", maxWidth: 460, overflow: "hidden" }}>
            <div style={{ padding: "13px 18px", borderBottom: `1px solid ${C.border}`, background: "linear-gradient(135deg,rgba(59,130,246,.08),rgba(99,102,241,.05))", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A" }}>✏️ Edit Report</div>
              <button onClick={() => setEditingReport(null)} style={{ background: "transparent", border: "none", color: C.muted, fontSize: 16, cursor: "pointer" }}>✕</button>
            </div>
            <div style={{ padding: "16px 18px", display: "flex", flexDirection: "column", gap: 10 }}>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 9 }}>
                <div>
                  <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 4 }}>PROJECT</div>
                  <input type="text" value={editForm.project} onChange={e => setEditForm(f => ({ ...f, project: e.target.value }))} style={inpE} />
                </div>
                <div>
                  <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 4 }}>LOCATION</div>
                  <select value={editForm.location} onChange={e => setEditForm(f => ({ ...f, location: e.target.value }))} style={inpE}>
                    {LOG_LOC_OPTS.map(l => <option key={l} value={l}>{l}</option>)}
                  </select>
                </div>
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 9 }}>
                <div>
                  <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 4 }}>TASK</div>
                  <select value={editForm.task} onChange={e => setEditForm(f => ({ ...f, task: e.target.value }))} style={inpE}>
                    {TASK_OPTS.map(t => <option key={t} value={t}>{t}</option>)}
                  </select>
                </div>
                <div>
                  <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 4 }}>MINUTES</div>
                  <input type="number" value={editForm.minutes} onChange={e => setEditForm(f => ({ ...f, minutes: e.target.value }))} style={inpE} />
                </div>
              </div>
              <div>
                <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 4 }}>DESCRIPTION</div>
                <textarea rows={3} value={editForm.description} onChange={e => setEditForm(f => ({ ...f, description: e.target.value }))} style={{ ...inpE, resize: "vertical", lineHeight: 1.5 }} />
              </div>
              <div style={{ display: "flex", gap: 8, marginTop: 2 }}>
                <button onClick={() => setEditingReport(null)} style={{ flex: 1, padding: "9px", borderRadius: 7, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>Cancel</button>
                <button onClick={saveEdit} style={{ flex: 2, padding: "9px", borderRadius: 7, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 12, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>→ Save Changes</button>
              </div>
            </div>
          </div>
        </div>
      )}

      <ReportsTable reports={todayReports} users={INITIAL_USERS} title="📋 Team Reports — Today" showReporter={true} onEdit={startEdit} />

      {/* ── Lead's Own Recent Submissions ── */}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 16, overflow: "hidden" }}>
        <div style={{ padding: "14px 18px", borderBottom: `1px solid ${C.border}` }}>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A" }}>📋 My Recent Submissions</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>Your own submitted reports · click ✏️ to edit</div>
        </div>
        <div style={{ padding: "12px 14px", display: "flex", flexDirection: "column", gap: 8, maxHeight: 400, overflowY: "auto" }}>
          {myOwnReports.length === 0 && (
            <div style={{ textAlign: "center", padding: "28px", color: C.muted, fontSize: 12 }}>No reports submitted yet. Use Log Time to add entries.</div>
          )}
          {myOwnReports.slice(0, 10).map(r => (
            leadEditId === r.id ? (
              <div key={r.id} style={{ background: "#F5F1EC", border: `1px solid ${C.accent}40`, borderRadius: 9, padding: "12px 13px" }}>
                <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 9 }}>
                  <div style={{ fontSize: 11, fontWeight: 600, color: C.accent, fontFamily: MONO }}>✏️ Editing — {fmtDate(r.date)}</div>
                  <button onClick={() => setLeadEditId(null)} style={{ background: "transparent", border: "none", color: C.muted, fontSize: 14, cursor: "pointer", padding: 2 }}>✕</button>
                </div>
                <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8 }}>
                    <div><div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>PROJECT</div><input type="text" value={leadEditForm.project} onChange={e => setLeadEditForm(f => ({ ...f, project: e.target.value }))} style={inpE} /></div>
                    <div><div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>LOCATION</div><select value={leadEditForm.location} onChange={e => setLeadEditForm(f => ({ ...f, location: e.target.value }))} style={inpE}>{LOG_LOC_OPTS.map(l => <option key={l} value={l}>{l}</option>)}</select></div>
                    <div><div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>DATE</div><input type="date" value={leadEditForm.date} onChange={e => setLeadEditForm(f => ({ ...f, date: e.target.value }))} max={DEMO_TODAY} style={{ ...inpE, cursor: "pointer", fontFamily: MONO }} /></div>
                  </div>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
                    <div><div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>TASK</div><select value={leadEditForm.task} onChange={e => setLeadEditForm(f => ({ ...f, task: e.target.value }))} style={inpE}>{TASK_OPTS.map(t => <option key={t} value={t}>{t}</option>)}</select></div>
                    <div><div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>MINUTES</div><input type="number" value={leadEditForm.minutes} onChange={e => setLeadEditForm(f => ({ ...f, minutes: e.target.value }))} style={inpE} /></div>
                  </div>
                  <div><div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>DESCRIPTION</div><textarea rows={2} value={leadEditForm.description} onChange={e => setLeadEditForm(f => ({ ...f, description: e.target.value }))} style={{ ...inpE, resize: "vertical", lineHeight: 1.5 }} /></div>
                  <div style={{ display: "flex", gap: 7, marginTop: 2 }}>
                    <button onClick={() => setLeadEditId(null)} style={{ flex: 1, padding: "7px", borderRadius: 6, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 11, fontWeight: 600, cursor: "pointer" }}>Cancel</button>
                    <button onClick={() => saveLeadEdit(r.id)} style={{ flex: 2, padding: "7px", borderRadius: 6, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 11, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>→ Save Changes</button>
                  </div>
                </div>
              </div>
            ) : (
              <div key={r.id} style={{ background: "#F5F1EC", border: `1px solid ${C.border}`, borderRadius: 9, padding: "10px 13px" }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 4 }}>
                  <div style={{ fontSize: 11, fontWeight: 600, color: "#0A0A0A" }}>{r.project || r.task || "Work Entry"}</div>
                  <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                    <span style={{ fontSize: 11, color: C.cyan, fontFamily: MONO, fontWeight: 600 }}>{r.minutes}m</span>
                    <button onClick={() => startLeadEdit(r)}
                      style={{ padding: "2px 9px", borderRadius: 5, border: `1px solid ${C.border}`, background: "transparent", color: C.muted, fontSize: 10, cursor: "pointer", fontFamily: MONO, transition: "all .13s" }}
                      onMouseEnter={e => { e.currentTarget.style.borderColor = C.accent; e.currentTarget.style.color = C.accent; }}
                      onMouseLeave={e => { e.currentTarget.style.borderColor = C.border; e.currentTarget.style.color = C.muted; }}>✏️ Edit</button>
                  </div>
                </div>
                <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 4 }}>{fmtDate(r.date)} · {r.location}</div>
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

/* ─── EMPLOYEE DASHBOARD (UPDATED) ──────────────────────────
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
    setEditingId(r.id);
    setEditForm({ project: r.project || "", task: r.task || "", location: r.location || "", minutes: String(r.minutes || ""), description: r.description || "", date: r.date || DEMO_TODAY });
  };

  const saveEdit = (id) => {
    if (editReport) editReport(id, { project: editForm.project, task: editForm.task, location: editForm.location, minutes: parseInt(editForm.minutes) || 0, description: editForm.description, date: editForm.date });
    setEditingId(null);
  };

  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 20 }}>
      {/* Banner */}
      <div style={{ background: "linear-gradient(135deg,rgba(16,185,129,.1),rgba(6,182,212,.06))", border: `1px solid ${C.border}`, borderRadius: 14, padding: "20px 26px", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 21, fontWeight: 700, color: "#0A0A0A" }}>Hey, {user.name.split(" ")[0]}! 👋</div>
          <div style={{ fontSize: 13, color: C.muted, marginTop: 4 }}>
            {todayReports.length > 0 ? `✅ You've submitted ${todayReports.length} report${todayReports.length > 1 ? "s" : ""} today. Submit more anytime!` : "⚠️ No report logged yet today — you can submit multiple entries!"}
          </div>
        </div>
        <div style={{ fontSize: 52 }}>👤</div>
      </div>

      {/* Stats */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 14 }}>
        <StatCard icon="📋" label="Total Reports" value={myReports.length}               sub="All submissions"   color={C.accent} />
        <StatCard icon="📅" label="Days Active"   value={daysActive}                     sub="Days with entries" color={C.green} />
        <StatCard icon="⏱"  label="Hours Logged" value={`${Math.round(totalMins / 60)}h`} sub="Total tracked"   color={C.cyan} />
      </div>

      {/* Recent Submissions — full width, with inline Edit */}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 16, overflow: "hidden" }}>
        <div style={{ padding: "14px 18px", borderBottom: `1px solid ${C.border}` }}>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A" }}>📋 Recent Submissions</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>Multiple entries per day are allowed · click ✏️ to edit any report</div>
        </div>
        <div style={{ padding: "12px 14px", display: "flex", flexDirection: "column", gap: 8, maxHeight: 480, overflowY: "auto" }}>
          {myReports.length === 0 && (
            <div style={{ textAlign: "center", padding: "32px", color: C.muted, fontSize: 12 }}>No reports yet. Log your first entry above!</div>
          )}
          {myReports.slice(0, 10).map(r => (
            editingId === r.id ? (
              /* ── Inline edit card ── */
              <div key={r.id} style={{ background: "#F5F1EC", border: `1px solid ${C.accent}40`, borderRadius: 9, padding: "12px 13px" }}>
                <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 9 }}>
                  <div style={{ fontSize: 11, fontWeight: 600, color: C.accent, fontFamily: MONO }}>✏️ Editing — {fmtDate(r.date)}</div>
                  <button onClick={() => setEditingId(null)} style={{ background: "transparent", border: "none", color: C.muted, fontSize: 14, cursor: "pointer", padding: 2 }}>✕</button>
                </div>
                <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8 }}>
                    <div>
                      <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>PROJECT</div>
                      <input type="text" value={editForm.project} onChange={e => setEditForm(f => ({ ...f, project: e.target.value }))} style={inpE} />
                    </div>
                    <div>
                      <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>LOCATION</div>
                      <select value={editForm.location} onChange={e => setEditForm(f => ({ ...f, location: e.target.value }))} style={inpE}>
                        {LOG_LOC_OPTS.map(l => <option key={l} value={l}>{l}</option>)}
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
                        {TASK_OPTS.map(t => <option key={t} value={t}>{t}</option>)}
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
                    <button onClick={() => saveEdit(r.id)} style={{ flex: 2, padding: "7px", borderRadius: 6, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 11, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>→ Save Changes</button>
                  </div>
                </div>
              </div>
            ) : (
              /* ── Normal report card with Edit button ── */
              <div key={r.id} style={{ background: "#F5F1EC", border: `1px solid ${C.border}`, borderRadius: 9, padding: "10px 13px" }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 4 }}>
                  <div style={{ fontSize: 11, fontWeight: 600, color: "#0A0A0A" }}>{r.project || r.task || "Work Entry"}</div>
                  <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                    <span style={{ fontSize: 11, color: C.cyan, fontFamily: MONO, fontWeight: 600 }}>{r.minutes}m</span>
                    <button
                      onClick={() => startEdit(r)}
                      style={{ padding: "2px 9px", borderRadius: 5, border: `1px solid ${C.border}`, background: "transparent", color: C.muted, fontSize: 10, cursor: "pointer", fontFamily: MONO, transition: "all .13s" }}
                      onMouseEnter={e => { e.currentTarget.style.borderColor = C.accent; e.currentTarget.style.color = C.accent; }}
                      onMouseLeave={e => { e.currentTarget.style.borderColor = C.border; e.currentTarget.style.color = C.muted; }}
                    >
                      ✏️ Edit
                    </button>
                  </div>
                </div>
                <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 4 }}>{fmtDate(r.date)} · {r.location}</div>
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

/* ─── TEAM REPORTS PAGE (LEAD) ───────────────────────────── */
/* ─── REPORT EXPORT MODAL ─────────────────────────────────── */
function ReportExportModal({ role, user, reports, users, onClose }) {

  /* ── Deduplicated user list (INITIAL_USERS + runtime users, no dupes by id) ── */
  const allUsers = useMemo(() => {
    const seen = new Set();
    return [...INITIAL_USERS, ...users].filter(u => {
      if (seen.has(u.id)) return false;
      seen.add(u.id);
      return true;
    });
  }, [users]);

  /* ── Teams available per role ── */
  const availableTeams = useMemo(() => {
    if (role === "admin") {
      const dynamicTeams = [...new Set(users.map(u => u.team).filter(Boolean))].sort();
      return ["All", ...dynamicTeams];
    }
    if (role === "lead") return [allUsers.find(u => u.id === (user.leadId || user.id))?.team || user.team || ""];
    return [];
  }, [role, user, users, allUsers]);

  const [selectedTeam, setSelectedTeam] = useState(role === "lead" ? availableTeams[0] : "All");

  /* ── Multi-select member state: Set of ids, empty = all ── */
  const [selectedIds, setSelectedIds] = useState(new Set());

  const [dateFilter, setDateFilter] = useState("today");
  const [customFrom, setCustomFrom] = useState("");
  const [customTo,   setCustomTo]   = useState("");

  /* ── Unique members for the checklist (deduped, role-scoped) ── */
  const availableMembers = useMemo(() => {
    if (role === "employee") return [];
    if (role === "lead") {
      const myLeadId = user.leadId || user.id;
      const leadUser = allUsers.find(u => u.id === myLeadId);
      const emps = allUsers.filter(u => u.role === "employee" && u.leadId === myLeadId);
      return leadUser ? [{ ...leadUser, pos: leadUser.pos || "Team Lead", _isLead: true }, ...emps] : emps;
    }
    /* admin — leads first (as section headers), then employees, both scoped by team */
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

  /* ── Date range helper ── */
  const getRange = () => {
    if (dateFilter === "today")  return { from: DEMO_TODAY, to: DEMO_TODAY, label: "Today" };
    if (dateFilter === "week")   { const d = new Date(_today); d.setDate(_today.getDate()-6); return { from: _fmt(d), to: DEMO_TODAY, label: "This_Week" }; }
    if (dateFilter === "month")  { const d = new Date(_today); d.setDate(1); return { from: _fmt(d), to: DEMO_TODAY, label: "This_Month" }; }
    if (dateFilter === "custom") return { from: customFrom, to: customTo || customFrom, label: customFrom && customTo ? `${customFrom}_to_${customTo}` : customFrom ? `From_${customFrom}` : "Custom" };
    return { from: null, to: null, label: "All_Time" };
  };

  /* ── Filtered report pool ── */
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

  /* ── Export ── */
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

    const rows = filteredReports.map(r => {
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
        "Task Type":      r.task           || "",
        "Minutes Worked": r.minutes        || 0,
        "Hours Worked":   parseFloat(hrs)  || 0,
        "Description":    r.description    || "",
      };
    });
    rows.push({
      "Name": "", "Email ID": "", "Role": "", "Team": "",
      "Date": "", "Location": "", "Project Name": "", "Task Type": "",
      "Minutes Worked": "", "Hours Worked": "", "Description": ""
    });
    rows.push({
      "Name": "TOTAL", "Email ID": `${filteredReports.length} records`,
      "Role": "", "Team": "",
      "Date": "", "Location": "", "Project Name": "", "Task Type": "",
      "Minutes Worked": totalMins,
      "Hours Worked": parseFloat((totalMins / 60).toFixed(2)),
      "Description": ""
    });

    const ws = XLSX.utils.json_to_sheet(rows);
    ws["!cols"] = [
      { wch: 20 }, // Name
      { wch: 28 }, // Email ID
      { wch: 10 }, // Role
      { wch: 14 }, // Team
      { wch: 14 }, // Date
      { wch: 12 }, // Location
      { wch: 26 }, // Project Name
      { wch: 18 }, // Task Type
      { wch: 16 }, // Minutes Worked
      { wch: 14 }, // Hours Worked
      { wch: 60 }, // Description
    ];
    ["A1","B1","C1","D1","E1","F1","G1","H1","I1","J1","K1"].forEach(ref => {
      if (ws[ref]) ws[ref].s = { font: { bold: true }, fill: { fgColor: { rgb: "1E3A5F" } }, alignment: { horizontal: "center" } };
    });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "WorkPulse Report");
    XLSX.writeFile(wb, fileName);
    onClose();
  };

  /* ── Styles ── */
  const inpS = { padding: "8px 12px", borderRadius: 8, border: `1px solid ${C.border}`, background: "#F0EBE3", color: "#0A0A0A", fontSize: 12, outline: "none", fontFamily: MONO, width: "100%", boxSizing: "border-box" };
  const chip  = (active) => ({ padding: "7px 14px", borderRadius: 7, border: `1px solid ${active ? C.accent : C.border}`, background: active ? `${C.accent}18` : "transparent", color: active ? C.accent : C.dim, fontSize: 11, fontWeight: active ? 700 : 500, cursor: "pointer", fontFamily: MONO, transition: "all .15s" });

  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.82)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1100, padding: 20 }}
      onClick={e => { if (e.target === e.currentTarget) onClose(); }}>
      <div style={{ background: "#FFFFFF", border: `1px solid ${C.border}`, borderRadius: 18, width: "100%", maxWidth: 580, maxHeight: "90vh", overflow: "hidden", display: "flex", flexDirection: "column", boxShadow: "0 32px 100px rgba(0,0,0,.7)" }}>

        {/* ── Header ── */}
        <div style={{ padding: "18px 24px", borderBottom: `1px solid ${C.border}`, background: "linear-gradient(135deg,rgba(59,130,246,.12),rgba(99,102,241,.07))", display: "flex", alignItems: "center", justifyContent: "space-between", flexShrink: 0 }}>
          <div>
            <div style={{ fontFamily: SYNE, fontSize: 16, fontWeight: 800, color: "#0A0A0A" }}>📥 Export Report</div>
            <div style={{ fontSize: 10, color: C.muted, marginTop: 3, fontFamily: MONO }}>Configure filters · Download as .xlsx Excel file</div>
          </div>
          <button onClick={onClose} style={{ background: "rgba(255,255,255,.06)", border: `1px solid ${C.border}`, color: C.dim, fontSize: 16, cursor: "pointer", borderRadius: 8, width: 32, height: 32, display: "flex", alignItems: "center", justifyContent: "center" }}>✕</button>
        </div>

        {/* ── Scrollable body ── */}
        <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 20, overflowY: "auto" }}>

          {/* ── Employee badge ── */}
          {role === "employee" && (
            <div style={{ background: "rgba(59,130,246,.08)", border: `1px solid ${C.accent}30`, borderRadius: 10, padding: "10px 14px", display: "flex", alignItems: "center", gap: 10 }}>
              <div style={{ width: 34, height: 34, borderRadius: 9, background: GRAD_EMP, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 12, fontWeight: 700, color: "#fff" }}>{getInitials(user.name)}</div>
              <div>
                <div style={{ fontSize: 12, fontWeight: 700, color: "#0A0A0A", fontFamily: SYNE }}>{user.name}</div>
                <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{user.team} · Personal Reports Only</div>
              </div>
            </div>
          )}

          {/* ── Team selector (admin only) ── */}
          {role === "admin" && (
            <div>
              <div style={{ fontSize: 10, fontWeight: 700, color: C.dim, fontFamily: MONO, letterSpacing: ".07em", marginBottom: 7 }}>TEAM</div>
              <select value={selectedTeam} onChange={e => setSelectedTeam(e.target.value)} style={inpS}>
                <option value="All">🏢 All Teams</option>
                {["Engineering","Design","QA"].map(t => <option key={t} value={t}>{t}</option>)}
              </select>
            </div>
          )}
          {role === "lead" && (
            <div>
              <div style={{ fontSize: 10, fontWeight: 700, color: C.dim, fontFamily: MONO, letterSpacing: ".07em", marginBottom: 7 }}>TEAM</div>
              <div style={{ ...inpS, background: "#F8F5F0", color: C.muted, cursor: "not-allowed", display: "flex", alignItems: "center", height: 38 }}>
                🔒 {availableTeams[0]}
              </div>
            </div>
          )}

          {/* ── Multi-select member checklist ── */}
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
                  {isAllSelected ? "✓ All selected" : "Select All"}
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
                        {checked && <span style={{ color: "#fff", fontSize: 10, fontWeight: 900, lineHeight: 1 }}>✓</span>}
                      </div>
                      {/* Avatar */}
                      <div style={{ width: 28, height: 28, borderRadius: 8, background: checked ? GRAD_ACC : "#1A2740", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 10, fontWeight: 700, color: checked ? "#fff" : C.dim, flexShrink: 0, transition: "all .12s" }}>
                        {getInitials(m.name)}
                      </div>
                      <div style={{ flex: 1, minWidth: 0 }}>
                        <div style={{ fontSize: 12, fontWeight: checked ? 700 : 500, color: checked ? C.text : C.dim, fontFamily: SYNE, transition: "color .12s" }}>{m.name}</div>
                        <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{m.team} · {m.pos || m.role}</div>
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
                          style={{ background: "transparent", border: "none", color: C.accent, cursor: "pointer", fontSize: 11, lineHeight: 1, padding: 0, marginLeft: 2 }}>✕</button>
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

          {/* ── Date Filter Chips ── */}
          <div>
            <div style={{ fontSize: 10, fontWeight: 700, color: C.dim, fontFamily: MONO, letterSpacing: ".07em", marginBottom: 8 }}>DATE RANGE</div>
            <div style={{ display: "flex", gap: 7, flexWrap: "wrap" }}>
              {[["today","📅 Today"],["week","📅 This Week"],["month","📅 This Month"],["custom","🗓 Custom"]].map(([v,lbl]) => (
                <button key={v} style={chip(dateFilter===v)} onClick={() => setDateFilter(v)}>{lbl}</button>
              ))}
            </div>
          </div>

          {/* ── Custom date inputs ── */}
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

          {/* ── Preview Stats ── */}
          <div style={{ background: "#F0EBE3", border: `1px solid ${C.border}`, borderRadius: 12, padding: "14px 18px", display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 0 }}>
            {[
              { val: filteredReports.length, lbl: "RECORDS",    color: C.accent },
              { val: `${Math.round(totalMins/60*10)/10}h`, lbl: "TOTAL HRS", color: C.cyan },
              { val: totalMins, lbl: "TOTAL MINS", color: C.green },
            ].map(({ val, lbl, color }, i) => (
              <div key={lbl} style={{ textAlign: "center", borderLeft: i > 0 ? `1px solid ${C.border}` : "none", padding: "0 8px" }}>
                <div style={{ fontSize: 22, fontWeight: 800, color, fontFamily: SYNE, lineHeight: 1.2 }}>{val}</div>
                <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginTop: 4, letterSpacing: ".06em" }}>{lbl}</div>
              </div>
            ))}
          </div>

          {/* ── Excel columns ── */}
          <div style={{ background: "rgba(59,130,246,.05)", border: `1px solid ${C.accent}20`, borderRadius: 10, padding: "10px 14px" }}>
            <div style={{ fontSize: 10, color: C.dim, fontFamily: MONO, letterSpacing: ".06em", marginBottom: 6 }}>EXCEL COLUMNS</div>
            <div style={{ display: "flex", gap: 7, flexWrap: "wrap" }}>
              {["Name","Email ID","Role","Team","Date","Location","Project Name","Task Type","Minutes Worked","Hours Worked","Description"].map(c => (
                <span key={c} style={{ fontSize: 10, padding: "3px 9px", borderRadius: 5, background: `${C.accent}15`, color: C.accent, fontFamily: MONO, border: `1px solid ${C.accent}25` }}>{c}</span>
              ))}
            </div>
          </div>

          {/* ── Validations ── */}
          {isCustomBad && (
            <div style={{ background: "rgba(245,158,11,.08)", border: `1px solid ${C.amber}30`, borderRadius: 9, padding: "9px 13px", fontSize: 11, color: C.amber, fontFamily: MONO }}>
              ⚠️ Please select both From and To dates for a custom range.
            </div>
          )}
          {filteredReports.length === 0 && !isCustomBad && (
            <div style={{ background: "rgba(239,68,68,.08)", border: `1px solid ${C.red}30`, borderRadius: 9, padding: "9px 13px", fontSize: 11, color: C.red, fontFamily: MONO }}>
              ⚠️ No records match the selected filters. Adjust your selection.
            </div>
          )}

          {/* ── Actions ── */}
          <div style={{ display: "flex", gap: 10 }}>
            <button onClick={onClose}
              style={{ flex: 1, padding: "12px", borderRadius: 9, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer", fontFamily: SYNE }}>
              Cancel
            </button>
            <button onClick={handleExport} disabled={!canExport}
              style={{ flex: 2, padding: "12px", borderRadius: 9, border: "none", background: canExport ? GRAD_ACC : C.border, color: "#fff", fontSize: 13, fontWeight: 700, cursor: canExport ? "pointer" : "not-allowed", fontFamily: SYNE, opacity: canExport ? 1 : .55, transition: "opacity .2s" }}>
              ⬇ Download Excel ({filteredReports.length} rows)
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

/* ─── TEAM REPORTS PAGE ───────────────────────────────────── */
function TeamReportsPage({ user, reports, users }) {
  const leadId = user.leadId || user.id;
  const myEmps = users.filter(u => u.role === "employee" && (u.leadId === leadId || u.leadId === user.id));
  const allTeamMembers = [user, ...myEmps];

  /* ── Filter state ── */
  const [filter, setFilter]         = useState("today");
  const [customFrom, setCustomFrom] = useState("");
  const [customTo, setCustomTo]     = useState("");
  const [userFilter, setUserFilter] = useState("all");
  const [locFilter,  setLocFilter]  = useState("all");
  const [taskFilter, setTaskFilter] = useState("all");
  const [projFilter, setProjFilter] = useState("all");
  const [q, setQ]                   = useState("");
  const [showExport, setShowExport] = useState(false);

  /* Normalise for comparison */
  const norm = v => (v ? String(v).trim().toLowerCase() : "");

  /* ── Report Status tracker ── */
  const [trackerDate, setTrackerDate] = useState(DEMO_TODAY);
  const trackerReports     = useMemo(() => reports.filter(r => (r.leadId === leadId || r.userId === user.id) && r.date === trackerDate), [reports, leadId, user.id, trackerDate]);
  const trackerSubmittedIds = useMemo(() => new Set(trackerReports.map(r => r.userId)), [trackerReports]);
  const trackerDateLabel   = trackerDate === DEMO_TODAY ? "Today" : trackerDate;

  /* ── Unique projects for the project filter dropdown ── */
  const projectOptions = useMemo(() => {
    const set = new Set(reports.filter(r => r.leadId === leadId || r.userId === user.id).map(r => (r.project || "").trim()).filter(Boolean));
    return [...set].sort();
  }, [reports, leadId, user.id]);

  /* ── Data pipeline ── */
  const poolAll    = useMemo(() => reports.filter(r => r.leadId === leadId || r.userId === user.id), [reports, leadId, user.id]);
  const poolByUser = useMemo(() => userFilter === "all" ? poolAll : poolAll.filter(r => r.userId === userFilter), [poolAll, userFilter]);
  const filteredByDate = useMemo(() => filterByDate(poolByUser, filter, customFrom, customTo), [poolByUser, filter, customFrom, customTo]);
  const filteredRows   = useMemo(() => filteredByDate.filter(r => {
    if (locFilter  !== "all" && norm(r.location) !== norm(locFilter))  return false;
    if (taskFilter !== "all" && norm(r.task)     !== norm(taskFilter)) return false;
    if (projFilter !== "all" && norm(r.project)  !== norm(projFilter)) return false;
    if (!q) return true;
    const person = [...INITIAL_USERS, ...users].find(u => u.id === r.userId);
    const hay = [
      person?.name  || "",
      r.project     || "",
      r.task        || "",
      r.location    || "",
      r.description || "",
    ].join(" ").toLowerCase();
    return hay.includes(q.toLowerCase().trim());
  }), [filteredByDate, locFilter, taskFilter, projFilter, q, users]);

  /* ── Stats based on filteredRows (respects ALL active filters) ── */
  const totalMins       = filteredRows.reduce((s, r) => s + (parseInt(r.minutes) || 0), 0);
  const uniqueReporters = new Set(filteredRows.map(r => r.userId)).size;
  const reporterIds     = new Set(filteredRows.map(r => r.userId));
  const missingCount    = myEmps.filter(e => !trackerSubmittedIds.has(e.id)).length;
  const dateLabel       = filter === "today" ? "Today" : filter === "week" ? "This Week" : filter === "month" ? "This Month"
    : filter === "custom" && customFrom ? (customTo ? `${customFrom} → ${customTo}` : `From ${customFrom}`) : "All Time";

  /* ── Team member breakdown (mirrors admin lead-breakdown) ── */
  const memberBreakdown = myEmps.map(emp => {
    const empReports = filteredRows.filter(r => r.userId === emp.id);
    const hrs        = Math.round(empReports.reduce((s, r) => s + (parseInt(r.minutes) || 0), 0) / 60);
    const submitted  = empReports.length > 0;
    return { ...emp, count: empReports.length, hrs, submitted };
  });

  const inpS = { padding: "6px 10px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 11, outline: "none", fontFamily: MONO };

  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 18 }}>
      {showExport && <ReportExportModal role="lead" user={user} reports={reports} users={users} onClose={() => setShowExport(false)} />}

      {/* ── Filter Bar ── */}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: "14px 18px", display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>📅 Date & Team Filter</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>Filter your team's reports by date, member, location or task</div>
        </div>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap", alignItems: "center" }}>
          <DateFilter filter={filter} setFilter={setFilter} customFrom={customFrom} setCustomFrom={setCustomFrom} customTo={customTo} setCustomTo={setCustomTo} />
          {/* Member picker */}
          <select value={userFilter} onChange={e => setUserFilter(e.target.value)}
            style={{ padding: "6px 12px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 11, outline: "none", fontFamily: MONO }}>
            <option value="all">All Members</option>
            <option value={user.id}>{user.name} (Me)</option>
            {myEmps.map(e => <option key={e.id} value={e.id}>{e.name}</option>)}
          </select>
          {/* Location */}
          <select value={locFilter} onChange={e => setLocFilter(e.target.value)}
            style={{ padding: "6px 12px", borderRadius: 7, border: `1px solid ${locFilter !== "all" ? C.cyan : C.border}`, background: "#FAF7F4", color: locFilter !== "all" ? C.cyan : "#0A0A0A", fontSize: 11, outline: "none", fontFamily: MONO }}>
            <option value="all">All Locations</option>
            {LOG_LOC_OPTS.map(l => <option key={l} value={l}>{l}</option>)}
          </select>
          {/* Task Type */}
          <select value={taskFilter} onChange={e => setTaskFilter(e.target.value)}
            style={{ padding: "6px 12px", borderRadius: 7, border: `1px solid ${taskFilter !== "all" ? C.purple : C.border}`, background: "#FAF7F4", color: taskFilter !== "all" ? C.purple : "#0A0A0A", fontSize: 11, outline: "none", fontFamily: MONO }}>
            <option value="all">All Task Types</option>
            {TASK_OPTS.map(t => <option key={t} value={t}>{t}</option>)}
          </select>
          <button onClick={() => setShowExport(true)}
            style={{ padding: "7px 14px", borderRadius: 8, border: `1px solid ${C.green}50`, background: `${C.green}12`, color: C.green, fontSize: 11, fontWeight: 700, cursor: "pointer", fontFamily: MONO, display: "flex", alignItems: "center", gap: 6, whiteSpace: "nowrap" }}
            onMouseEnter={e => { e.currentTarget.style.background = `${C.green}22`; }}
            onMouseLeave={e => { e.currentTarget.style.background = `${C.green}12`; }}>
            ⬇ Download Report
          </button>
        </div>
      </div>

      {/* ── Stat Cards ── */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 14 }}>
        <StatCard icon="📋" label="Total Reports"       value={filteredRows.length}              sub={dateLabel}                        color={C.accent} />
        <StatCard icon="👥" label="Active Reporters"    value={uniqueReporters}                  sub={`of ${myEmps.length} members`}    color={C.green}  />
        <StatCard icon="⚠️" label="Missing Reports"    value={missingCount}                     sub="Did not submit today"             color={C.red}    />
        <StatCard icon="⏱"  label="Hours Logged"       value={`${Math.round(totalMins / 60)}h`} sub="Total by team"                    color={C.cyan}   />
      </div>

      {/* ── Report Status Tracker ── */}
      <MissingTracker emps={myEmps} submitted={trackerSubmittedIds} dateLabel={trackerDateLabel} trackerDate={trackerDate} setTrackerDate={setTrackerDate} trackerReports={trackerReports} />

      {/* ── Member-wise Breakdown ── */}
      {memberBreakdown.length > 0 && (
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 12 }}>👥 Member-wise Breakdown — {dateLabel}</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 14 }}>
            {memberBreakdown.map((emp, i) => {
              const col = AVC[i % AVC.length][0];
              return (
                <div key={emp.id} style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, overflow: "hidden" }}>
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
                      {[["📋", emp.count, "reports"], ["⏱", `${emp.hrs}h`, "logged"], [emp.submitted ? "✅" : "⚠️", emp.submitted ? "Done" : "Missing", "status"]].map(([ic, val, lbl]) => (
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
                    <div style={{ textAlign: "right", fontSize: 9, color: C.muted, fontFamily: MONO, marginTop: 3 }}>{emp.submitted ? "Submitted" : "Not submitted"} · {emp.count} entries</div>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* ── Search ── */}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: "12px 18px" }}>
        <input type="text" placeholder="🔍 Search by name, project, task..." value={q} onChange={e => setQ(e.target.value)}
          style={{ width: "100%", padding: "9px 13px", borderRadius: 8, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none", boxSizing: "border-box" }} />
      </div>

      <ReportsTable reports={filteredRows} users={[...INITIAL_USERS, ...users]} title={`📋 Team Reports — ${dateLabel}`} showReporter={true} />
    </div>
  );
}


/* ─── ORG REPORTS PAGE (ADMIN) ───────────────────────────── */
function OrgReportsPage({ reports, users, csvRows = 0, onDownloadCSV, onClearCSV }) {
  const [filter, setFilter] = useState("today");
  const [customFrom, setCustomFrom] = useState("");
  const [customTo, setCustomTo] = useState("");
  const [leadFilter, setLeadFilter] = useState("all");
  const [userFilter, setUserFilter] = useState("all");
  const [locFilter,  setLocFilter]   = useState("all");
  const [taskFilter, setTaskFilter]  = useState("all");
  const [q, setQ] = useState("");
  const [showExport, setShowExport] = useState(false);

  /* Normalise a field value for comparison: trim + lowercase */
  const norm = v => (v ? String(v).trim().toLowerCase() : "");

  /* Build the pool scoped by lead/team */
  const poolByLead = useMemo(() => leadFilter === "all" ? reports : reports.filter(r => r.leadId === leadFilter), [reports, leadFilter]);
  /* Scope by selected user */
  const poolByUser = useMemo(() => userFilter === "all" ? poolByLead : poolByLead.filter(r => r.userId === userFilter), [poolByLead, userFilter]);
  /* Date filter */
  const filteredByDate = useMemo(() => filterByDate(poolByUser, filter, customFrom, customTo), [poolByUser, filter, customFrom, customTo]);


  /* Apply remaining filters + search — AND logic */
  const filteredRows = useMemo(() => filteredByDate.filter(r => {
    if (locFilter  !== "all" && norm(r.location) !== norm(locFilter))  return false;
    if (taskFilter !== "all" && norm(r.task)     !== norm(taskFilter)) return false;
    if (!q) return true;
    const person = [...INITIAL_USERS, ...users].find(u => u.id === r.userId);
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
  const totalMins       = filteredRows.reduce((s, r) => s + (parseInt(r.minutes) || 0), 0);
  const uniqueReporters = new Set(filteredRows.map(r => r.userId)).size;
  const allEmps         = users.filter(u => u.role === "employee");
  const reporterIds     = new Set(filteredRows.map(r => r.userId));
  const missingCount    = allEmps.filter(e => !reporterIds.has(e.id)).length;
  const dateLabel       = filter === "today" ? "Today" : filter === "week" ? "This Week" : filter === "month" ? "This Month" : filter === "custom" && customFrom ? (customTo ? `${customFrom} → ${customTo}` : `From ${customFrom}`) : "All Time";

  /* Users available for the user filter (scoped by lead selection) */
  const availableUsers = useMemo(() => {
    const all = [...users.filter(u => u.role === "lead"), ...users.filter(u => u.role === "employee")];
    return leadFilter === "all" ? all : all.filter(u => u.leadId === leadFilter || u.id === leadFilter);
  }, [users, leadFilter]);

  const leadBreakdown = users.filter(u => u.role === "lead").map((l, idx) => {
    const color    = l.color || AVC[idx % AVC.length][0];
    const lr       = filteredRows.filter(r => r.leadId === l.id);
    const teamEmps = users.filter(u => u.role === "employee" && u.leadId === l.id);
    const submitters = new Set(lr.map(r => r.userId));
    const missing  = teamEmps.filter(e => !submitters.has(e.id)).length;
    return { ...l, color, count: lr.length, empCount: teamEmps.length, missing, hrs: Math.round(lr.reduce((s, r) => s + (parseInt(r.minutes) || 0), 0) / 60) };
  });

  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 18 }}>
      {showExport && <ReportExportModal role="admin" user={{ id:"admin1", name:"Super Admin", team:"All Teams" }} reports={reports} users={users} onClose={() => setShowExport(false)} />}

      {/* ── CSV Time-Log Export Panel ─────────────────────── */}
      <div style={{ background: "linear-gradient(135deg,rgba(16,185,129,.07),rgba(6,182,212,.05))", border: `1px solid ${C.green}30`, borderRadius: 12, padding: "14px 20px", display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
          <div style={{ width: 40, height: 40, borderRadius: 10, background: `${C.green}18`, border: `1px solid ${C.green}30`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18 }}>📂</div>
          <div>
            <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A" }}>Database Time-Log</div>
            <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>
              Auto-saved on every Log Time submission (employees &amp; leads) &nbsp;·&nbsp;
              <span style={{ color: C.green, fontWeight: 700 }}>{csvRows} row{csvRows !== 1 ? "s" : ""}</span> recorded
            </div>
            <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginTop: 2 }}>
              Columns: Email ID · Date · Location · Hours Worked · Project Name · Task Type · Destination · Submitted At
            </div>
          </div>
        </div>
        <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
          <button
            onClick={onDownloadCSV}
            style={{ padding: "8px 16px", borderRadius: 8, border: `1px solid ${C.green}50`, background: `${C.green}15`, color: C.green, fontSize: 11, fontWeight: 700, cursor: "pointer", fontFamily: MONO, display: "flex", alignItems: "center", gap: 6, whiteSpace: "nowrap", transition: "background .15s" }}
            onMouseEnter={e => e.currentTarget.style.background = `${C.green}28`}
            onMouseLeave={e => e.currentTarget.style.background = `${C.green}15`}>
            ⬇ Download CSV
          </button>

        </div>
      </div>

      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: "14px 18px", display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>📅 Date & Team Filter</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>Filter company-wide reports by date or team</div>
        </div>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap", alignItems: "center" }}>
          <DateFilter filter={filter} setFilter={setFilter} customFrom={customFrom} setCustomFrom={setCustomFrom} customTo={customTo} setCustomTo={setCustomTo} />
          <select value={leadFilter} onChange={e => { setLeadFilter(e.target.value); setUserFilter("all"); }}
            style={{ padding: "6px 12px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 11, outline: "none", fontFamily: MONO }}>
            <option value="all">All Teams</option>
            {users.filter(u => u.role === "lead").map(l => <option key={l.id} value={l.id}>{l.name} ({l.team})</option>)}
          </select>
          <select value={userFilter} onChange={e => setUserFilter(e.target.value)}
            style={{ padding: "6px 12px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 11, outline: "none", fontFamily: MONO }}>
            <option value="all">All Users</option>
            {availableUsers.map(u => <option key={u.id} value={u.id}>{u.name} ({u.role})</option>)}
          </select>
          <select value={locFilter} onChange={e => setLocFilter(e.target.value)}
            style={{ padding: "6px 12px", borderRadius: 7, border: `1px solid ${locFilter !== "all" ? C.cyan : C.border}`, background: "#FAF7F4", color: locFilter !== "all" ? C.cyan : "#0A0A0A", fontSize: 11, outline: "none", fontFamily: MONO }}>
            <option value="all">All Locations</option>
            {LOG_LOC_OPTS.map(l => <option key={l} value={l}>{l}</option>)}
          </select>
          <select value={taskFilter} onChange={e => setTaskFilter(e.target.value)}
            style={{ padding: "6px 12px", borderRadius: 7, border: `1px solid ${taskFilter !== "all" ? C.purple : C.border}`, background: "#FAF7F4", color: taskFilter !== "all" ? C.purple : "#0A0A0A", fontSize: 11, outline: "none", fontFamily: MONO }}>
            <option value="all">All Task Types</option>
            {TASK_OPTS.map(t => <option key={t} value={t}>{t}</option>)}
          </select>
          <button onClick={() => setShowExport(true)}
            style={{ padding: "7px 14px", borderRadius: 8, border: `1px solid ${C.green}50`, background: `${C.green}12`, color: C.green, fontSize: 11, fontWeight: 700, cursor: "pointer", fontFamily: MONO, display: "flex", alignItems: "center", gap: 6, whiteSpace: "nowrap" }}
            onMouseEnter={e => { e.currentTarget.style.background = `${C.green}22`; }}
            onMouseLeave={e => { e.currentTarget.style.background = `${C.green}12`; }}>
            ⬇ Download Report
          </button>
        </div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 14 }}>
        <StatCard icon="📋" label="Total Reports"    value={filteredRows.length}             sub={dateLabel}                        color={C.accent} />
        <StatCard icon="👥" label="Active Reporters" value={uniqueReporters}                 sub={`of ${allEmps.length} employees`} color={C.green} />
        <StatCard icon="⚠️" label="Missing Reports" value={missingCount}                    sub="Employees without entry"          color={C.red} />
        <StatCard icon="⏱"  label="Total Hours"     value={`${Math.round(totalMins / 60)}h`} sub="Org-wide logged"                color={C.cyan} />
      </div>

      <div>
        <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 12 }}>👔 Team-wise Breakdown — {dateLabel}</div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 14 }}>
          {leadBreakdown.map(l => (
            <div key={l.id} style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, overflow: "hidden" }}>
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
                  {[["📋", l.count, "reports"], ["⏱", `${l.hrs}h`, "logged"], ["⚠️", l.missing, "missing"]].map(([ic, val, lbl]) => (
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

      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: "12px 18px" }}>
        <input type="text" placeholder="🔍 Search by name, project, task..." value={q} onChange={e => setQ(e.target.value)}
          style={{ width: "100%", padding: "9px 13px", borderRadius: 8, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none", boxSizing: "border-box" }} />
      </div>
      <ReportsTable reports={filteredRows} users={[...INITIAL_USERS, ...users]} title={`📋 All Reports — ${dateLabel}`} showReporter={true} />
    </div>
  );
}

/* ─── MY REPORTS PAGE ─────────────────────────────────────── */
function MyReportsPage({ user, reports, editReport, deleteReport }) {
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
  const [activeTab, setActiveTab] = useState("edit");       // "edit" | "delete"
  const [confirmDelete, setConfirmDelete] = useState(false);
  const inpE = { width: "100%", padding: "7px 10px", borderRadius: 6, border: `1px solid ${C.border}`, background: "#F8F5F0", color: "#0A0A0A", fontSize: 11, outline: "none", boxSizing: "border-box" };

  const startEdit = (r) => {
    setEditingId(r.id);
    setActiveTab("edit");
    setConfirmDelete(false);
    setEditForm({ project: r.project || "", task: r.task || "", location: r.location || "", minutes: String(r.minutes || ""), description: r.description || "" });
  };
  const saveEdit = (id) => {
    if (editReport) editReport(id, { project: editForm.project, task: editForm.task, location: editForm.location, minutes: parseInt(editForm.minutes) || 0, description: editForm.description });
    setEditingId(null);
  };
  const handleDelete = (id) => {
    if (deleteReport) deleteReport(id);
    setEditingId(null);
    setConfirmDelete(false);
  };

  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 18 }}>
      {showExport && <ReportExportModal role="employee" user={user} reports={reports} users={[]} onClose={() => setShowExport(false)} />}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: "14px 18px", display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
        <div>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A" }}>📅 Filter Reports</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>View your submissions by date range</div>
        </div>
        <div style={{ display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
          <DateFilter filter={filter} setFilter={setFilter} customFrom={customFrom} setCustomFrom={setCustomFrom} customTo={customTo} setCustomTo={setCustomTo} />
          <button onClick={() => setShowExport(true)}
            style={{ padding: "7px 14px", borderRadius: 8, border: `1px solid ${C.green}50`, background: `${C.green}12`, color: C.green, fontSize: 11, fontWeight: 700, cursor: "pointer", fontFamily: MONO, display: "flex", alignItems: "center", gap: 6, whiteSpace: "nowrap" }}
            onMouseEnter={e => { e.currentTarget.style.background = `${C.green}22`; }}
            onMouseLeave={e => { e.currentTarget.style.background = `${C.green}12`; }}>
            ⬇ Download Report
          </button>
        </div>
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 14 }}>
        <StatCard icon="📋" label="Reports"    value={myReports.length}               sub="Submissions"       color={C.accent} />
        <StatCard icon="📅" label="Days Active" value={daysWithReports}               sub="Days with entries" color={C.green} />
        <StatCard icon="⏱"  label="Hours"      value={`${Math.round(totalMins / 60)}h`} sub="Total logged"   color={C.cyan} />
      </div>
      {byDate.length === 0 && <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: "48px", textAlign: "center", color: C.muted, fontSize: 13 }}>No reports found. Use Log Time to submit your first entry!</div>}
      {byDate.map(([date, reps]) => (
        <div key={date} style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, overflow: "hidden" }}>
          <div style={{ padding: "10px 16px", borderBottom: `1px solid ${C.border}`, background: "rgba(59,130,246,.04)", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
            <span style={{ fontFamily: SYNE, fontSize: 12, fontWeight: 700, color: date === DEMO_TODAY ? C.accent : C.dim }}>{date === DEMO_TODAY ? "📅 Today" : "📅"} {fmtDay(date)}</span>
            <div style={{ display: "flex", gap: 8 }}>
              <span style={{ fontSize: 11, color: C.muted, fontFamily: MONO }}>{reps.length} {reps.length === 1 ? "entry" : "entries"}</span>
              <span style={{ fontSize: 11, color: C.cyan, fontFamily: MONO }}>{Math.round(reps.reduce((s, r) => s + r.minutes, 0) / 60 * 10) / 10}h</span>
            </div>
          </div>
          <div style={{ padding: "10px 14px", display: "flex", flexDirection: "column", gap: 8 }}>
            {reps.map(r => (
              editingId === r.id ? (
                <div key={r.id} style={{ background: "#F5F1EC", border: `1px solid ${activeTab === "delete" ? C.red+"60" : C.accent+"40"}`, borderRadius: 9, padding: "11px 14px", transition: "border-color .2s" }}>

                  {/* ── Tab bar ── */}
                  <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 10 }}>
                    <div style={{ display: "flex", gap: 0, background: "#F8F5F0", borderRadius: 7, padding: 3, border: `1px solid ${C.border}` }}>
                      <button
                        onClick={() => { setActiveTab("edit"); setConfirmDelete(false); }}
                        style={{ padding: "5px 12px", borderRadius: 5, border: "none", background: activeTab === "edit" ? GRAD_ACC : "transparent", color: activeTab === "edit" ? "#fff" : C.muted, fontSize: 10, fontWeight: 700, cursor: "pointer", fontFamily: MONO, transition: "all .15s" }}>
                        ✏️ Edit Report
                      </button>
                      <button
                        onClick={() => { setActiveTab("delete"); setConfirmDelete(false); }}
                        style={{ padding: "5px 12px", borderRadius: 5, border: "none", background: activeTab === "delete" ? C.red : "transparent", color: activeTab === "delete" ? "#fff" : C.red, fontSize: 10, fontWeight: 700, cursor: "pointer", fontFamily: MONO, transition: "all .15s" }}>
                        🗑 Delete Report
                      </button>
                    </div>
                    <button onClick={() => { setEditingId(null); setConfirmDelete(false); }} style={{ background: "transparent", border: "none", color: C.muted, fontSize: 14, cursor: "pointer" }}>✕</button>
                  </div>

                  {/* ── EDIT TAB ── */}
                  {activeTab === "edit" && (
                    <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
                        <div>
                          <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>PROJECT</div>
                          <input type="text" value={editForm.project} onChange={e => setEditForm(f => ({ ...f, project: e.target.value }))} style={inpE} />
                        </div>
                        <div>
                          <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>LOCATION</div>
                          <select value={editForm.location} onChange={e => setEditForm(f => ({ ...f, location: e.target.value }))} style={inpE}>
                            {LOG_LOC_OPTS.map(l => <option key={l} value={l}>{l}</option>)}
                          </select>
                        </div>
                      </div>
                      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
                        <div>
                          <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginBottom: 3 }}>TASK</div>
                          <select value={editForm.task} onChange={e => setEditForm(f => ({ ...f, task: e.target.value }))} style={inpE}>
                            {TASK_OPTS.map(t => <option key={t} value={t}>{t}</option>)}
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
                      <div style={{ display: "flex", gap: 7 }}>
                        <button onClick={() => setEditingId(null)} style={{ flex: 1, padding: "7px", borderRadius: 6, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 11, fontWeight: 600, cursor: "pointer" }}>Cancel</button>
                        <button onClick={() => saveEdit(r.id)} style={{ flex: 2, padding: "7px", borderRadius: 6, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 11, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>→ Save Changes</button>
                      </div>
                    </div>
                  )}

                  {/* ── DELETE TAB ── */}
                  {activeTab === "delete" && (
                    <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                      {/* Report summary */}
                      <div style={{ background: "#F8F5F0", border: `1px solid ${C.red}30`, borderRadius: 8, padding: "10px 13px" }}>
                        <div style={{ fontSize: 11, fontWeight: 700, color: "#0A0A0A", marginBottom: 4 }}>{r.project || r.task || "Work Entry"}</div>
                        <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
                          <span style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>📅 {fmtDate(r.date)}</span>
                          <span style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>📍 {r.location}</span>
                          <span style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>⏱ {r.minutes}m</span>
                          <span style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>🏷 {r.task}</span>
                        </div>
                      </div>

                      {!confirmDelete ? (
                        <>
                          <div style={{ background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 8, padding: "10px 13px", fontSize: 11, color: C.red, fontFamily: MONO, lineHeight: 1.6 }}>
                            ⚠️ This will permanently delete this report from your history <strong>and permanently delete it from the database</strong>. This cannot be undone.
                          </div>
                          <div style={{ display: "flex", gap: 7 }}>
                            <button onClick={() => { setActiveTab("edit"); }} style={{ flex: 1, padding: "7px", borderRadius: 6, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 11, fontWeight: 600, cursor: "pointer" }}>Cancel</button>
                            <button
                              onClick={() => setConfirmDelete(true)}
                              style={{ flex: 2, padding: "7px", borderRadius: 6, border: `1px solid ${C.red}`, background: `${C.red}18`, color: C.red, fontSize: 11, fontWeight: 700, cursor: "pointer", fontFamily: SYNE }}>
                              🗑 I want to delete this report
                            </button>
                          </div>
                        </>
                      ) : (
                        <>
                          <div style={{ background: `${C.red}18`, border: `1px solid ${C.red}60`, borderRadius: 8, padding: "10px 13px", fontSize: 11, color: "#fff", fontFamily: MONO, fontWeight: 600, textAlign: "center" }}>
                            🚨 Are you absolutely sure? This action is irreversible.
                          </div>
                          <div style={{ display: "flex", gap: 7 }}>
                            <button onClick={() => setConfirmDelete(false)} style={{ flex: 1, padding: "7px", borderRadius: 6, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 11, fontWeight: 600, cursor: "pointer" }}>Go Back</button>
                            <button
                              onClick={() => handleDelete(r.id)}
                              style={{ flex: 2, padding: "7px", borderRadius: 6, border: "none", background: C.red, color: "#fff", fontSize: 11, fontWeight: 700, cursor: "pointer", fontFamily: SYNE }}>
                              ✅ Yes, Delete from Database
                            </button>
                          </div>
                        </>
                      )}
                    </div>
                  )}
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
                      <button
                        onClick={() => startEdit(r)}
                        style={{ padding: "2px 9px", borderRadius: 5, border: `1px solid ${C.border}`, background: "transparent", color: C.muted, fontSize: 10, cursor: "pointer", fontFamily: MONO }}
                        onMouseEnter={e => { e.currentTarget.style.borderColor = C.accent; e.currentTarget.style.color = C.accent; }}
                        onMouseLeave={e => { e.currentTarget.style.borderColor = C.border; e.currentTarget.style.color = C.muted; }}
                      >
                        ✏️ Edit
                      </button>
                    </div>
                  </div>
                  <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 4 }}>{r.location}</div>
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

/* ─── ANALYTICS PAGE ─────────────────────────────────────── */
function AnalyticsPage({ role, user, reports, users }) {
  const myReports = role === "employee" ? reports.filter(r => r.userId === user.id) : role === "lead" ? reports.filter(r => r.leadId === user.leadId) : reports;

  /* ── Dynamic current Mon-Sun week dates ── */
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

  /* ── Team report breakdown from live users state ── */
  const allTeams = [...new Set(users.filter(u => u.role === "employee").map(u => u.team).filter(Boolean))].sort();
  const teamData = role === "admin" ? allTeams.map(team => {
    const teamEmpIds = new Set(users.filter(u => u.role === "employee" && u.team === team).map(u => u.id));
    return { name: team, value: myReports.filter(r => teamEmpIds.has(r.userId)).length };
  }) : null;
  const TASK_COLORS = [C.accent, C.green, C.amber, C.pink, C.cyan];
  const LOC_COLORS  = ["#3B82F6", "#EF4444", "#F59E0B", "#10B981", "#8B5CF6", "#EC4899"];

  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 18 }}>
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
        <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, padding: "16px 18px" }}>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>📈 Weekly Trend</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 12 }}>Reports submitted per day — this week</div>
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
            <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>🏢 By Team</div>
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
            <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>⏱ Time by Day</div>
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
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>⚡ Task Breakdown</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 10 }}>Work category distribution</div>
          <ResponsiveContainer width="100%" height={190}>
            <PieChart>
              <Pie data={taskData} cx="50%" cy="50%" innerRadius={50} outerRadius={75} dataKey="value">
                {taskData.map((_, i) => <Cell key={i} fill={TASK_COLORS[i % TASK_COLORS.length]} />)}
              </Pie>
              <Tooltip content={<ChartTooltip />} />
              <Legend iconType="circle" iconSize={8} formatter={v => <span style={{ color: C.dim, fontSize: 11 }}>{v}</span>} />
            </PieChart>
          </ResponsiveContainer>
        </div>
        <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, padding: "16px 18px" }}>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>🌍 Location Spread</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginBottom: 10 }}>Report origin distribution</div>
          <ResponsiveContainer width="100%" height={190}>
            <PieChart>
              <Pie data={locData} cx="50%" cy="50%" innerRadius={50} outerRadius={75} dataKey="value">
                {locData.map((_, i) => <Cell key={i} fill={LOC_COLORS[i % LOC_COLORS.length]} />)}
              </Pie>
              <Tooltip content={<ChartTooltip />} />
              <Legend iconType="circle" iconSize={8} formatter={v => <span style={{ color: C.dim, fontSize: 11 }}>{v}</span>} />
            </PieChart>
          </ResponsiveContainer>
        </div>
      </div>
    </div>
  );
}

/* ─── PROFILE PAGE ───────────────────────────────────────── */
function ProfilePage({ user, role }) {
  const emp  = role === "employee" ? (EMPLOYEES.find(e => e.id === user.empId) || EMPLOYEES[0]) : null;
  const lead = role === "lead" ? LEADS.find(l => l.id === user.leadId) : null;
  const team = emp?.team || lead?.team || (role === "admin" ? "All Teams" : "—");
  const pos  = emp?.pos || (role === "lead" ? `${lead?.team || ""} Lead` : "Super Admin");
  return (
    <div style={{ padding: 24, maxWidth: 820, margin: "0 auto" }}>
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, overflow: "hidden" }}>
        <div style={{ height: 100, background: "linear-gradient(135deg,#3B82F6 0%,#6366F1 50%,#EC4899 100%)", position: "relative" }}>
          <div style={{ position: "absolute", bottom: -36, left: 26, width: 72, height: 72, borderRadius: 16, background: role === "admin" ? GRAD_ADMIN : role === "lead" ? GRAD_LEAD : GRAD_EMP, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 24, fontWeight: 700, color: "#fff", border: `4px solid ${C.card}` }}>{user.avatar}</div>
        </div>
        <div style={{ padding: "48px 26px 26px" }}>
          <div style={{ fontFamily: SYNE, fontSize: 22, fontWeight: 700, color: "#0A0A0A", marginBottom: 2 }}>{user.name}</div>
          <div style={{ fontSize: 12, color: C.accent, fontFamily: MONO, textTransform: "capitalize", marginBottom: 3 }}>{role}</div>
          <div style={{ fontSize: 13, color: C.muted, marginBottom: 22 }}>{user.email || "—"}</div>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
            {[["Team", team], ["Position", pos], ["Role", role.charAt(0).toUpperCase() + role.slice(1)], ["Status", "Active"]].map(([k, v]) => (
              <div key={k} style={{ background: "#F5F1EC", border: `1px solid ${C.border}`, borderRadius: 9, padding: "11px 14px" }}>
                <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 3 }}>{k.toUpperCase()}</div>
                <div style={{ fontSize: 13, fontWeight: 600, color: "#0A0A0A" }}>{v}</div>
              </div>
            ))}
          </div>
        </div>
      </div>
    </div>
  );
}

/* ─── SETTINGS PAGE ──────────────────────────────────────── */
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

  const handleSaveProfile = () => {
    setProfileErr("");
    if (!profileForm.name.trim()) { setProfileErr("Name is required"); return; }
    if (!profileForm.email.trim() || !profileForm.email.includes("@")) { setProfileErr("Valid email required"); return; }
    if (users.some(u => u.id !== user.id && u.email.toLowerCase() === profileForm.email.trim().toLowerCase())) {
      setProfileErr("This email is already taken by another account"); return;
    }
    const updatedUser = { ...user, name: profileForm.name.trim(), email: profileForm.email.trim().toLowerCase(), avatar: getInitials(profileForm.name.trim()) };
    setUsers(prev => prev.map(u => u.id === user.id ? updatedUser : u)); // auto-triggers dbSyncUsers via useEffect in App
    if (setUser) setUser(updatedUser); // update live session so Topbar reflects immediately
    setProfileDone(true);
    setTimeout(() => setProfileDone(false), 3000);
  };

  const handleChangePassword = () => {
    setPwErr("");
    if (!pwForm.current) { setPwErr("Enter your current password"); return; }
    const me = users.find(u => u.id === user.id);
    if (!me || me.password !== pwForm.current) { setPwErr("Current password is incorrect"); return; }
    if (!pwForm.next || pwForm.next.length < 6) { setPwErr("New password must be at least 6 characters"); return; }
    if (pwForm.next !== pwForm.confirm) { setPwErr("New passwords do not match"); return; }
    if (pwForm.next === pwForm.current) { setPwErr("New password must differ from current password"); return; }
    setUsers(prev => prev.map(u => u.id === user.id ? { ...u, password: pwForm.next } : u));
    setPwDone(true);
    setPwForm({ current: "", next: "", confirm: "" });
    setTimeout(() => setPwDone(false), 3000);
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

  const handleFpReset = () => {
    setFpErr("");
    if (!fpNew || fpNew.length < 6) { setFpErr("New password must be at least 6 characters"); return; }
    if (fpNew !== fpConfirm) { setFpErr("Passwords do not match"); return; }
    setUsers(prev => prev.map(u => u.id === user.id ? { ...u, password: fpNew } : u));
    setFpDone(true);
    setTimeout(() => closeForgot(), 2500);
  };

  const inp = { width: "100%", padding: "9px 12px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none", boxSizing: "border-box" };

  return (
    <div style={{ padding: 24, maxWidth: 600, margin: "0 auto", display: "flex", flexDirection: "column", gap: 18 }}>

      {/* ── Admin Edit Profile (name & email) ── */}
      {role === "admin" && (
        <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, overflow: "hidden" }}>
          <div style={{ padding: "14px 22px", borderBottom: `1px solid ${C.border}`, background: "linear-gradient(135deg,rgba(245,158,11,.08),rgba(239,68,68,.05))" }}>
            <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A" }}>✏️ Edit Profile</div>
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
                  style={inp}
                />
              </div>
            </div>
            {profileErr && (
              <div style={{ background: "rgba(239,68,68,.1)", border: `1px solid ${C.red}35`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red }}>⚠️ {profileErr}</div>
            )}
            {profileDone && (
              <div style={{ background: "rgba(16,185,129,.1)", border: `1px solid ${C.green}35`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.green }}>✅ Profile updated! Database synced automatically.</div>
            )}
            <button onClick={handleSaveProfile}
              style={{ padding: "11px", borderRadius: 8, border: "none", background: GRAD_ADMIN, color: "#fff", fontSize: 13, fontWeight: 700, fontFamily: SYNE, cursor: "pointer", marginTop: 2 }}>
              → Save Profile
            </button>
          </div>
        </div>
      )}

      {/* Change Password — for all roles */}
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
                <button onClick={() => setShowPwCurrent(v => !v)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", fontSize: 15, color: C.muted, padding: 0, lineHeight: 1 }}>{showPwCurrent ? "🙈" : "👁"}</button>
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
                <button onClick={() => setShowPwNext(v => !v)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", fontSize: 15, color: C.muted, padding: 0, lineHeight: 1 }}>{showPwNext ? "🙈" : "👁"}</button>
              </div>
            </div>
            <div>
              <div style={{ fontSize: 10, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 5 }}>CONFIRM NEW PASSWORD</div>
              <div style={{ position: "relative" }}>
                <input type={showPwConfirm ? "text" : "password"} placeholder="Re-enter new password" value={pwForm.confirm}
                  onChange={e => setPwForm(f => ({ ...f, confirm: e.target.value }))}
                  style={{ ...inp, paddingRight: 36 }} />
                <button onClick={() => setShowPwConfirm(v => !v)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", fontSize: 15, color: C.muted, padding: 0, lineHeight: 1 }}>{showPwConfirm ? "🙈" : "👁"}</button>
              </div>
            </div>
            {pwErr && (
              <div style={{ background: "rgba(239,68,68,.1)", border: `1px solid ${C.red}35`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red }}>⚠️ {pwErr}</div>
            )}
            <button onClick={handleChangePassword} disabled={pwDone}
              style={{ padding: "11px", borderRadius: 8, border: "none", background: pwDone ? C.green : GRAD_ACC, color: "#fff", fontSize: 13, fontWeight: 700, fontFamily: SYNE, cursor: pwDone ? "default" : "pointer", marginTop: 2, transition: "background .2s" }}>
              {pwDone ? "✅ Password Updated!" : "→ Update Password"}
            </button>
          </div>
      </div>

      {/* ── Forgot Password Modal ── */}
      {showForgot && (
        <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.45)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 16 }}
          onClick={e => { if (e.target === e.currentTarget) closeForgot(); }}>
          <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 16, width: "100%", maxWidth: 420, overflow: "hidden" }}>

            {/* Modal header */}
            <div style={{ padding: "14px 20px", borderBottom: `1px solid ${C.border}`, background: "linear-gradient(135deg,rgba(99,102,241,.1),rgba(59,130,246,.07))", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div>
                <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A" }}>🔑 Reset Password</div>
                <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginTop: 2 }}>
                  Step {fpStep} of 2 — {fpStep === 1 ? "Verify your identity" : "Set a new password"}
                </div>
              </div>
              <button onClick={closeForgot} style={{ background: "transparent", border: "none", color: C.muted, fontSize: 18, cursor: "pointer", lineHeight: 1 }}>✕</button>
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
                    ℹ️ Enter the registered email address linked to your account to verify your identity.
                  </div>
                  <div>
                    <div style={{ fontSize: 10, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 5 }}>REGISTERED EMAIL</div>
                    <input type="email" placeholder={`e.g. ${user.email}`} value={fpEmail}
                      onChange={e => setFpEmail(e.target.value)}
                      onKeyDown={e => e.key === "Enter" && handleFpVerify()}
                      style={inp} />
                  </div>
                  {fpErr && <div style={{ background: "rgba(239,68,68,.1)", border: `1px solid ${C.red}35`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red }}>⚠️ {fpErr}</div>}
                  <div style={{ display: "flex", gap: 8, marginTop: 2 }}>
                    <button onClick={closeForgot} style={{ flex: 1, padding: "10px", borderRadius: 7, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>Cancel</button>
                    <button onClick={handleFpVerify} style={{ flex: 2, padding: "10px", borderRadius: 7, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 12, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>→ Verify Email</button>
                  </div>
                </div>
              ) : (
                /* Step 2: set new password */
                <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
                  <div style={{ background: `${C.green}10`, border: `1px solid ${C.green}25`, borderRadius: 8, padding: "10px 13px", fontSize: 11, color: C.green }}>
                    ✓ Identity verified — <span style={{ fontFamily: MONO }}>{fpEmail}</span>
                  </div>
                  <div>
                    <div style={{ fontSize: 10, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 5 }}>NEW PASSWORD</div>
                    <div style={{ position: "relative" }}>
                      <input type={showFpNew ? "text" : "password"} placeholder="At least 6 characters" value={fpNew}
                        onChange={e => setFpNew(e.target.value)}
                        style={{ ...inp, paddingRight: 36 }} />
                      <button onClick={() => setShowFpNew(v => !v)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", fontSize: 15, color: C.muted, padding: 0, lineHeight: 1 }}>{showFpNew ? "🙈" : "👁"}</button>
                    </div>
                  </div>
                  <div>
                    <div style={{ fontSize: 10, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 5 }}>CONFIRM NEW PASSWORD</div>
                    <div style={{ position: "relative" }}>
                      <input type={showFpConfirm ? "text" : "password"} placeholder="Re-enter new password" value={fpConfirm}
                        onChange={e => setFpConfirm(e.target.value)}
                        onKeyDown={e => e.key === "Enter" && handleFpReset()}
                        style={{ ...inp, paddingRight: 36 }} />
                      <button onClick={() => setShowFpConfirm(v => !v)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", fontSize: 15, color: C.muted, padding: 0, lineHeight: 1 }}>{showFpConfirm ? "🙈" : "👁"}</button>
                    </div>
                  </div>
                  {fpErr && <div style={{ background: "rgba(239,68,68,.1)", border: `1px solid ${C.red}35`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red }}>⚠️ {fpErr}</div>}
                  <div style={{ display: "flex", gap: 8, marginTop: 2 }}>
                    <button onClick={() => { setFpStep(1); setFpErr(""); }} style={{ flex: 1, padding: "10px", borderRadius: 7, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>← Back</button>
                    <button onClick={handleFpReset} style={{ flex: 2, padding: "10px", borderRadius: 7, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 12, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>→ Reset Password</button>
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

/* ─── LOG TIME PAGE ──────────────────────────────────────── */
function LogTimePage({ user, addReport }) {
  return (
    <div style={{ padding: 24, maxWidth: 640, margin: "0 auto" }}>
      <LogTimeForm user={user} addReport={addReport} />
    </div>
  );
}

/* ─── TEAMS PAGE ─────────────────────────────────────────── */
function TeamsPage({ reports, users, setUsers, role, skipNextSync }) {
  const [expanded, setExpanded]     = useState({});
  const [editingId, setEditingId]   = useState(null);   // lead.id being renamed
  const [draftName, setDraftName]   = useState("");
  const [renameErr, setRenameErr]   = useState("");
  const [renameBusy, setRenameBusy] = useState(false);
  const [renameOk, setRenameOk]     = useState(null);   // lead.id that just succeeded

  /* Local team name map: { [lead.id]: "Live Team Name" }
     Fetched fresh from the DB every time TeamsPage mounts so a rename
     is always reflected after navigation or re-login — no stale cache. */
  const [teamNames, setTeamNames] = useState({});

  useEffect(() => {
    /* Show static names immediately so nothing flickers while fetching */
    const fallback = Object.fromEntries(LEADS.map(l => [l.id, l.team]));
    setTeamNames(fallback);

    /* Fetch authoritative names from WorkPulse_Teams (keyed by leadId).
       If the table is empty this is the first ever load — seed it with
       the current static names so future renames have a base row to MERGE. */
    fetch(`${API_BASE}/teams/names`)
      .then(r => r.json())
      .then(data => {
        if (!Array.isArray(data.teams)) return;

        if (data.teams.length === 0) {
          /* First run — seed WorkPulse_Teams from static LEADS so renames
             can MERGE against an existing row going forward.              */
          fetch(`${API_BASE}/teams/seed`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              teams: LEADS.map(l => ({ leadId: l.id, teamName: l.team })),
            }),
          }).catch(() => {});
          /* teamNames stays as the static fallback — that IS correct here */
          return;
        }

        /* Build leadId → teamName map from DB and apply it */
        setTeamNames(prev => {
          const next = { ...prev };
          data.teams.forEach(({ leadId, teamName }) => {
            if (leadId && teamName) next[leadId] = teamName;
          });
          return next;
        });
      })
      .catch(() => {
        /* Network/server error — static fallback already showing; also
           try the users prop as a secondary source.                      */
        setTeamNames(prev => {
          const next = { ...prev };
          LEADS.forEach(lead => {
            const dbLead = users.find(u => u.email === lead.email && u.role === "lead");
            if (dbLead?.team) { next[lead.id] = dbLead.team; return; }
            const anyMember = users.find(u => u.leadId === lead.id);
            if (anyMember?.team) next[lead.id] = anyMember.team;
          });
          return next;
        });
      });
  }, []); // runs on every TeamsPage mount — intentionally no deps

  const toggle = id => setExpanded(prev => ({ ...prev, [id]: !prev[id] }));

  /* Current display name: local override → users array → static LEADS fallback */
  const getTeamName = (lead) => {
    if (teamNames[lead.id]) return teamNames[lead.id];
    const liveUser = users.find(u => u.role === "lead" && (u.id === lead.id || u.email === lead.email));
    return liveUser?.team || lead.team;
  };

  const startEdit = (lead, e) => {
    e.stopPropagation();
    setEditingId(lead.id);
    setDraftName(getTeamName(lead));
    setRenameErr("");
  };

  const cancelEdit = (e) => {
    if (e) e.stopPropagation();
    setEditingId(null);
    setDraftName("");
    setRenameErr("");
  };

  const saveEdit = async (lead, e) => {
    if (e) e.stopPropagation();
    const oldName = getTeamName(lead);
    const newName = draftName.trim();
    if (!newName)            { setRenameErr("Team name cannot be empty."); return; }
    if (newName === oldName) { cancelEdit(); return; }

    setRenameBusy(true);
    setRenameErr("");
    try {
      await dbRenameTeam(oldName, newName, lead.id);

      /* 1. Update local display immediately — this is what the user sees */
      setTeamNames(prev => ({ ...prev, [lead.id]: newName }));

      /* 2. Update users state for UI consistency (other pages like Analytics).
            Skip the auto-sync useEffect — the DB was already updated by
            dbRenameTeam above; letting dbSyncUsers run would overwrite it
            with stale team names still in the users array.                */
      if (skipNextSync) skipNextSync.current = true;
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
      {LEADS.map((lead, li) => {
        const teamName  = getTeamName(lead);
        const teamEmps  = EMPLOYEES.filter(e => e.lead === lead.id);
        const todayReps = reports ? reports.filter(r => r.leadId === lead.id && r.date === DEMO_TODAY) : [];
        const reportedIds = new Set(todayReps.map(r => r.userId));
        const reported  = teamEmps.filter(e => reportedIds.has(e.id)).length;
        const pct       = teamEmps.length ? Math.round((reported / teamEmps.length) * 100) : 0;
        const isOpen    = !!expanded[lead.id];
        const isEditing = editingId === lead.id;
        const justSaved = renameOk === lead.id;

        return (
          <div key={lead.id} style={{ background: C.card, border: `1px solid ${isOpen ? lead.color + "55" : C.border}`, borderRadius: 14, overflow: "hidden", transition: "border-color .2s" }}>
            {/* Colour bar */}
            <div style={{ height: 4, background: lead.color }} />

            {/* Clickable header */}
            <div
              onClick={() => !isEditing && toggle(lead.id)}
              style={{ padding: "16px 20px", cursor: isEditing ? "default" : "pointer", display: "flex", alignItems: "center", gap: 14, userSelect: "none" }}
            >
              {/* Avatar */}
              <div style={{ width: 44, height: 44, borderRadius: 12, background: `${lead.color}20`, border: `1px solid ${lead.color}40`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 14, fontWeight: 700, color: lead.color, flexShrink: 0 }}>{lead.avatar}</div>

              {/* Info — name row with inline edit */}
              <div style={{ flex: 1, minWidth: 0 }}>
                {isEditing ? (
                  /* ── Inline rename input ── */
                  <div onClick={e => e.stopPropagation()} style={{ display: "flex", flexDirection: "column", gap: 4 }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                      <input
                        autoFocus
                        value={draftName}
                        onChange={e => { setDraftName(e.target.value); setRenameErr(""); }}
                        onKeyDown={e => { if (e.key === "Enter") saveEdit(lead, e); if (e.key === "Escape") cancelEdit(e); }}
                        style={{ flex: 1, padding: "5px 9px", borderRadius: 7, border: `1px solid ${renameErr ? C.red : C.accent}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 13, fontWeight: 700, fontFamily: SYNE, outline: "none", maxWidth: 220 }}
                      />
                      <button
                        onClick={e => saveEdit(lead, e)}
                        disabled={renameBusy}
                        style={{ padding: "5px 12px", borderRadius: 7, border: "none", background: C.accent, color: "#fff", fontSize: 11, fontWeight: 700, cursor: renameBusy ? "wait" : "pointer", opacity: renameBusy ? .7 : 1, fontFamily: MONO }}
                      >
                        {renameBusy ? "…" : "Save"}
                      </button>
                      <button
                        onClick={cancelEdit}
                        style={{ padding: "5px 10px", borderRadius: 7, border: `1px solid ${C.border}`, background: "transparent", color: C.muted, fontSize: 11, fontWeight: 600, cursor: "pointer", fontFamily: MONO }}
                      >
                        Cancel
                      </button>
                    </div>
                    {renameErr && (
                      <div style={{ fontSize: 10, color: C.red, fontFamily: MONO, paddingLeft: 2, lineHeight: 1.5, background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 6, padding: "6px 9px", marginTop: 2 }}>⚠️ {renameErr}</div>
                    )}
                  </div>
                ) : (
                  /* ── Display mode ── */
                  <div style={{ display: "flex", alignItems: "center", gap: 7 }}>
                    <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A" }}>
                      {teamName} Team
                    </div>
                    {justSaved && (
                      <span style={{ fontSize: 10, color: C.green, fontFamily: MONO, background: `${C.green}15`, padding: "2px 7px", borderRadius: 6 }}>✓ Saved</span>
                    )}
                    {/* Edit pencil — admin only */}
                    {role === "admin" && (
                      <button
                        onClick={e => startEdit(lead, e)}
                        title="Rename team"
                        style={{ background: "transparent", border: `1px solid ${C.border}`, borderRadius: 6, padding: "2px 7px", cursor: "pointer", fontSize: 11, color: C.muted, lineHeight: 1, display: "flex", alignItems: "center", gap: 3, transition: "all .15s" }}
                        onMouseEnter={e => { e.currentTarget.style.borderColor = C.accent; e.currentTarget.style.color = C.accent; }}
                        onMouseLeave={e => { e.currentTarget.style.borderColor = C.border; e.currentTarget.style.color = C.muted; }}
                      >
                        ✏️ <span style={{ fontFamily: MONO, fontSize: 10 }}>Rename</span>
                      </button>
                    )}
                  </div>
                )}
                {!isEditing && (
                  <div style={{ fontSize: 11, color: C.muted, marginTop: 1 }}>Lead: {lead.name} · {teamEmps.length} members</div>
                )}
              </div>

              {/* Mini avatar chips */}
              {!isEditing && (
                <div style={{ display: "flex", gap: 4, flexWrap: "nowrap" }}>
                  {teamEmps.slice(0, 5).map(e => (
                    <div key={e.id} title={e.name}
                      style={{ width: 26, height: 26, borderRadius: 7, background: `${lead.color}20`, border: `1px solid ${lead.color}40`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 8, fontWeight: 700, color: lead.color, opacity: reportedIds.has(e.id) ? 1 : .45 }}>
                      {e.avatar}
                    </div>
                  ))}
                  {teamEmps.length > 5 && <div style={{ width: 26, height: 26, borderRadius: 7, background: C.border, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 8, color: C.muted, fontFamily: MONO }}>+{teamEmps.length - 5}</div>}
                </div>
              )}

              {/* Progress + chevron */}
              {!isEditing && (
                <div style={{ display: "flex", flexDirection: "column", alignItems: "flex-end", gap: 4, flexShrink: 0, minWidth: 80 }}>
                  <span style={{ fontSize: 10, color: pct === 100 ? C.green : C.amber, fontFamily: MONO }}>{reported}/{teamEmps.length} today</span>
                  <div style={{ width: 80, height: 4, background: C.border, borderRadius: 2 }}>
                    <div style={{ height: "100%", width: `${pct}%`, background: `linear-gradient(90deg,${lead.color},${lead.color}99)`, borderRadius: 2, transition: "width .5s" }} />
                  </div>
                </div>
              )}

              {/* Chevron */}
              {!isEditing && (
                <div style={{ fontSize: 16, color: C.muted, transition: "transform .25s", transform: isOpen ? "rotate(180deg)" : "rotate(0deg)", flexShrink: 0 }}>⌄</div>
              )}
            </div>

            {/* Slide-down member list */}
            {isOpen && !isEditing && (
              <div style={{ borderTop: `1px solid ${C.border}`, padding: "14px 20px", display: "flex", flexDirection: "column", gap: 8, background: "#F5F1EC" }}>
                <div style={{ fontSize: 10, fontWeight: 600, color: C.muted, fontFamily: MONO, letterSpacing: ".06em", marginBottom: 4 }}>TEAM MEMBERS — {teamEmps.length} total</div>
                {teamEmps.map((emp, i) => {
                  const hasReported = reportedIds.has(emp.id);
                  return (
                    <div key={emp.id} style={{ display: "flex", alignItems: "center", gap: 12, padding: "10px 14px", borderRadius: 10, border: `1px solid ${hasReported ? lead.color + "30" : C.border}`, background: hasReported ? `${lead.color}06` : "transparent", transition: "all .15s" }}>
                      <Avatar initials={emp.avatar} index={li * 4 + i} size={34} radius={9} />
                      <div style={{ flex: 1, minWidth: 0 }}>
                        <div style={{ fontSize: 13, fontWeight: 600, color: "#0A0A0A" }}>{emp.name}</div>
                        <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{emp.pos} · {emp.email}</div>
                      </div>
                      <div style={{ display: "flex", alignItems: "center", gap: 8, flexShrink: 0 }}>
                        <span style={{ fontSize: 10, padding: "2px 8px", borderRadius: 10, background: emp.status === "active" ? `${C.green}15` : `${C.red}15`, color: emp.status === "active" ? C.green : C.red, border: `1px solid ${emp.status === "active" ? C.green : C.red}25`, fontFamily: MONO }}>{emp.status}</span>
                        <span style={{ fontSize: 14 }} title={hasReported ? "Reported today" : "Not yet reported"}>{hasReported ? "✅" : "⏳"}</span>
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

/* ─── EMPLOYEES PAGE ─────────────────────────────────────── */
function EmployeesPage({ user, role, users, setUsers, setPage }) {
  const leadId = user.leadId || "l1";
  const myTeam = role === "lead" ? EMPLOYEES.filter(e => e.lead === leadId) : EMPLOYEES;
  const [selectedEmp, setSelectedEmp] = useState(null);

  return (
    <div style={{ padding: 24 }}>
      <EmpTable
        employees={myTeam}
        leads={LEADS}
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

/* ─── EMPLOYEE PROFILE MODAL ─────────────────────────────── */
function EmployeeProfileModal({ emp, users, setUsers, role, setPage, onClose }) {
  const [showPromote, setShowPromote] = useState(false);

  /* Find full user record for join date */
  const userRecord = users.find(u => u.id === emp.id) || {};
  const joinedDate = userRecord.createdAt ? fmtDate(userRecord.createdAt.slice(0, 10)) : "—";

  /* Find team lead name */
  const leadUser = users.find(u => u.id === emp.leadId || u.id === emp.lead) || {};
  const leadName = leadUser.name || LEADS.find(l => l.id === (emp.leadId || emp.lead))?.name || "—";

  const ovl = { position: "fixed", inset: 0, background: "rgba(0,0,0,.78)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 16 };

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
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 16, width: "100%", maxWidth: 440, overflow: "hidden", boxShadow: "0 24px 64px rgba(0,0,0,.6)" }}>
        {/* Header gradient bar */}
        <div style={{ height: 90, background: "linear-gradient(135deg,#3B82F6 0%,#6366F1 60%,#EC4899 100%)", position: "relative" }}>
          <button onClick={onClose} style={{ position: "absolute", top: 12, right: 12, background: "rgba(0,0,0,.35)", border: "none", color: "#fff", borderRadius: 7, width: 28, height: 28, fontSize: 15, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}>✕</button>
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
              ["📧 Email", emp.email],
              ["🏢 Team", emp.team],
              ["👔 Team Lead", leadName],
              ["📅 Joined", joinedDate],
              ["🔘 Status", emp.status || "active"],
            ].map(([label, value]) => (
              <div key={label} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "9px 13px", background: "#F5F1EC", borderRadius: 9, border: `1px solid ${C.border}` }}>
                <span style={{ fontSize: 11, color: C.muted, fontFamily: MONO }}>{label}</span>
                <span style={{ fontSize: 12, fontWeight: 600, color: "#0A0A0A" }}>{value}</span>
              </div>
            ))}
          </div>

          {/* Promote button — admin only */}
          {role === "admin" && (
            <button
              onClick={() => setShowPromote(true)}
              style={{ width: "100%", padding: "11px", borderRadius: 9, border: "none", background: "linear-gradient(135deg,#F59E0B,#EF4444)", color: "#fff", fontSize: 13, fontWeight: 700, fontFamily: SYNE, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", gap: 8 }}
              onMouseEnter={e => e.currentTarget.style.opacity = ".88"}
              onMouseLeave={e => e.currentTarget.style.opacity = "1"}
            >
              ⭐ Promote as New Lead
            </button>
          )}
        </div>
      </div>
    </div>
  );
}

/* ─── PROMOTE LEAD MODAL ─────────────────────────────────── */
function PromoteLeadModal({ emp, users, setUsers, setPage, onClose, onBack }) {
  const [mode, setMode]   = useState(null);       // "existing" | "new"
  const [selLead, setSelLead] = useState("");
  const [done, setDone]   = useState(false);
  const [err,  setErr]    = useState("");

  const allLeads = users.filter(u => u.role === "lead");
  const ovl = { position: "fixed", inset: 0, background: "rgba(0,0,0,.82)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1100, padding: 16 };
  const inp = { width: "100%", padding: "9px 12px", borderRadius: 8, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none", boxSizing: "border-box" };

  const handlePromote = () => {
    if (!selLead) { setErr("Please select a team lead to replace."); return; }
    const targetLead = users.find(u => u.id === selLead);
    if (!targetLead) { setErr("Lead not found."); return; }

    setUsers(prev => prev.map(u => {
      // Promoted employee → becomes lead, adopts the team
      if (u.id === emp.id) return { ...u, role: "lead", leadId: emp.id, team: targetLead.team, pos: `${targetLead.team} Lead`, empId: undefined };
      // Old lead → demoted to employee
      if (u.id === targetLead.id) return { ...u, role: "employee", empId: targetLead.id };
      // Team members of old lead → now report to promoted employee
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
            <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A" }}>⭐ Promote as New Lead</div>
            <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO, marginTop: 2 }}>Promoting: {emp.name}</div>
          </div>
          <button onClick={onBack} style={{ background: "transparent", border: "none", color: C.muted, fontSize: 17, cursor: "pointer", padding: 4 }}>✕</button>
        </div>

        <div style={{ padding: 20, display: "flex", flexDirection: "column", gap: 16 }}>
          {/* Mode selector */}
          {!done && (
            <div>
              <div style={{ fontSize: 9, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 8 }}>ASSIGN TO WHICH TEAM?</div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 9 }}>
                {[["existing","🏢","Existing Team","Replace a current lead"],["new","✨","New Team","Create a brand-new team"]].map(([k, ic, ti, de]) => (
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

          {/* Existing team — lead dropdown */}
          {mode === "existing" && !done && (
            <div>
              <div style={{ fontSize: 9, fontWeight: 600, color: C.dim, fontFamily: MONO, letterSpacing: ".05em", marginBottom: 6 }}>SELECT LEAD TO REPLACE *</div>
              <select value={selLead} onChange={e => { setSelLead(e.target.value); setErr(""); }} style={inp}>
                <option value="">Choose a lead...</option>
                {allLeads.map(l => (
                  <option key={l.id} value={l.id}>{l.name} — {l.team} Team</option>
                ))}
              </select>
              {selLead && (
                <div style={{ marginTop: 8, padding: "9px 12px", background: "rgba(239,68,68,.07)", border: `1px solid ${C.red}30`, borderRadius: 8, fontSize: 11, color: C.muted, lineHeight: 1.5 }}>
                  ⚠️ <strong style={{ color: "#0A0A0A" }}>{users.find(u => u.id === selLead)?.name}</strong> will be demoted to Employee.<br />
                  <strong style={{ color: "#0A0A0A" }}>{emp.name}</strong> will become the new {users.find(u => u.id === selLead)?.team} Lead.
                </div>
              )}
              {err && <div style={{ marginTop: 6, background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red }}>⚠️ {err}</div>}
            </div>
          )}

          {/* New team — redirect info */}
          {mode === "new" && !done && (
            <div style={{ padding: "12px 14px", background: "rgba(59,130,246,.07)", border: `1px solid ${C.accent}25`, borderRadius: 9, fontSize: 12, color: C.dim, lineHeight: 1.6 }}>
              ℹ️ You'll be taken to <strong style={{ color: C.accent }}>Create User/Team → New Team</strong> where you can name the new team and assign members to <strong style={{ color: "#0A0A0A" }}>{emp.name}</strong>.
            </div>
          )}

          {/* Success */}
          {done && (
            <div style={{ padding: "16px", textAlign: "center", background: `${C.green}10`, border: `1px solid ${C.green}30`, borderRadius: 10 }}>
              <div style={{ fontSize: 28, marginBottom: 8 }}>🎉</div>
              <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: C.green }}>Promoted Successfully!</div>
              <div style={{ fontSize: 11, color: C.muted, marginTop: 4 }}>{emp.name} is now a Team Lead.</div>
            </div>
          )}

          {/* Actions */}
          {!done && (
            <div style={{ display: "flex", gap: 9 }}>
              <button onClick={onBack} style={{ flex: 1, padding: "10px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>← Back</button>
              {mode === "existing" && (
                <button onClick={handlePromote} style={{ flex: 2, padding: "10px", borderRadius: 8, border: "none", background: "linear-gradient(135deg,#F59E0B,#EF4444)", color: "#fff", fontSize: 12, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>
                  ⭐ Confirm Promotion
                </button>
              )}
              {mode === "new" && (
                <button onClick={handleNewTeam} style={{ flex: 2, padding: "10px", borderRadius: 8, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 12, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>
                  → Go to Create Team
                </button>
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
function EditUserModal({ editedUser, users, setUsers, isAdmin, onClose }) {
  /* Password field starts blank — user must type a new one to change it */
  const [form, setForm] = useState({ name: editedUser.name, email: editedUser.email, password: "", team: editedUser.team || "", pos: editedUser.pos || "", status: editedUser.status || "active" });
  const [done, setDone] = useState(false); const [err, setErr] = useState("");
  const [showPw, setShowPw] = useState(false);

  /* ── Promote section ── */
  const [showPromote, setShowPromote] = useState(false);
  const [promoteTarget, setPromoteTarget] = useState(null);   // "lead" | "admin" | "employee"
  const [teamChoice, setTeamChoice]     = useState(null);    // "existing" | "new"
  const [existingTeamSel, setExistingTeamSel] = useState(""); // for existing-team pick
  const [newTeamName, setNewTeamName]   = useState("");
  const [selMembers, setSelMembers]     = useState(new Set());
  const [promoteDone, setPromoteDone]   = useState(false);
  const [promoteErr, setPromoteErr]     = useState("");

  const inp = { width: "100%", padding: "9px 12px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none", boxSizing: "border-box" };
  const chipBtn = (active, color) => ({ padding: "8px 14px", borderRadius: 8, border: `1px solid ${active ? color : C.border}`, background: active ? `${color}18` : "transparent", color: active ? color : C.dim, fontSize: 11, fontWeight: active ? 700 : 500, cursor: "pointer", transition: "all .15s" });

  const userRole = editedUser.role;
  const allEmps  = users.filter(u => u.role === "employee" && u.id !== editedUser.id);
  const existingTeams = [...new Set(users.filter(u => u.role === "lead").map(u => u.team).filter(Boolean))];

  /* members from a different team than the new team being formed */
  const crossTeam = [...selMembers].map(id => users.find(u => u.id === id)).filter(m => m && m.team && m.team !== newTeamName.trim());

  const toggleMember = id => setSelMembers(prev => { const n = new Set(prev); n.has(id) ? n.delete(id) : n.add(id); return n; });

  /* ── Save basic edits ── */
  const save = async () => {
    if (!form.name.trim() || !form.email.trim()) { setErr("Name and email are required"); return; }
    if (users.some(u => u.email.toLowerCase() === form.email.toLowerCase() && u.id !== editedUser.id)) { setErr("Email already used"); return; }
    /* If a new password was typed, update it server-side (bcrypt hashed) */
    if (form.password && form.password.trim().length > 0) {
      if (form.password.trim().length < 6) { setErr("Password min 6 characters"); return; }
      await dbUpdatePassword(editedUser.id, form.password.trim()).catch(console.warn);
    }
    /* Save everything except the password field into local state */
    const { password: _pw, ...safeForm } = form;
    setUsers(prev => prev.map(u => u.id === editedUser.id ? { ...u, ...safeForm } : u));
    setDone(true); setTimeout(() => onClose(), 900);
  };

  /* ── Execute promotion ── */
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
    <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.45)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 16 }} onClick={e => { if (e.target === e.currentTarget) onClose(); }}>
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, width: "100%", maxWidth: 480, maxHeight: "92vh", display: "flex", flexDirection: "column", overflow: "hidden" }}>

        {/* Header */}
        <div style={{ padding: "14px 20px", borderBottom: `1px solid ${C.border}`, background: "linear-gradient(135deg,rgba(59,130,246,.08),rgba(99,102,241,.05))", display: "flex", alignItems: "center", justifyContent: "space-between", flexShrink: 0 }}>
          <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A" }}>✏️ Edit Account — {editedUser.name}</div>
          <button onClick={onClose} style={{ background: "transparent", border: "none", color: C.muted, fontSize: 17, cursor: "pointer", padding: 4 }}>✕</button>
        </div>

        {/* Scrollable body */}
        <div style={{ padding: 20, display: "flex", flexDirection: "column", gap: 12, overflowY: "auto" }}>

          {/* Basic fields */}
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
            <div><div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 4 }}>FULL NAME *</div><input type="text" value={form.name} onChange={e => setForm(f => ({ ...f, name: e.target.value }))} style={inp} /></div>
            <div><div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 4 }}>EMAIL *</div><input type="email" value={form.email} onChange={e => setForm(f => ({ ...f, email: e.target.value }))} style={inp} /></div>
          </div>

          {/* Password with eye toggle */}
          <div>
            <div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 4 }}>NEW PASSWORD <span style={{ color: C.muted }}>(leave blank to keep current)</span></div>
            <div style={{ position: "relative" }}>
              <input type={showPw ? "text" : "password"} placeholder="••••••• (unchanged)" value={form.password} onChange={e => setForm(f => ({ ...f, password: e.target.value }))} style={{ ...inp, paddingRight: 38 }} />
              <button onClick={() => setShowPw(p => !p)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "transparent", border: "none", color: C.muted, cursor: "pointer", fontSize: 15, padding: 2, lineHeight: 1 }} title={showPw ? "Hide" : "Show"}>{showPw ? "🙈" : "👁"}</button>
            </div>
          </div>

          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
            <div>
              <div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 4 }}>TEAM</div>
              {isAdmin ? <select value={form.team} onChange={e => setForm(f => ({ ...f, team: e.target.value }))} style={inp}>{TEAM_OPTS.map(t => <option key={t}>{t}</option>)}</select>
                : <div style={{ ...inp, color: C.dim, display: "flex", alignItems: "center" }}>{form.team}</div>}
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
              <span style={{ fontSize: 12, fontWeight: 600, color: isActive ? C.green : C.red, fontFamily: MONO }}>{isActive ? "✅ Active" : "🔴 Inactive"}</span>
            </div>
          </div>

          {err && <div style={{ background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red }}>⚠️ {err}</div>}

          {/* Save row */}
          <div style={{ display: "flex", gap: 9 }}>
            <button onClick={onClose} style={{ flex: 1, padding: "10px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>Cancel</button>
            <button onClick={save} disabled={done} style={{ flex: 2, padding: "10px", borderRadius: 8, border: "none", background: done ? C.green : GRAD_ACC, color: "#fff", fontSize: 12, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>
              {done ? "✅ Saved!" : "→ Save Changes"}
            </button>
          </div>

          {/* ── Promote / Change Role divider ── */}
          {userRole !== "admin" && (
            <>
              <div style={{ display: "flex", alignItems: "center", gap: 8, margin: "4px 0" }}>
                <div style={{ flex: 1, height: 1, background: C.border }} />
                <button onClick={() => { setShowPromote(p => !p); setPromoteTarget(null); setTeamChoice(null); setPromoteErr(""); setPromoteDone(false); }}
                  style={{ padding: "5px 14px", borderRadius: 20, border: `1px solid ${showPromote ? C.amber + "80" : C.border}`, background: showPromote ? `${C.amber}12` : "transparent", color: showPromote ? C.amber : C.muted, fontSize: 10, fontWeight: 700, cursor: "pointer", fontFamily: MONO, letterSpacing: ".04em", display: "flex", alignItems: "center", gap: 5, whiteSpace: "nowrap" }}>
                  🚀 {showPromote ? "Hide Promote" : "Promote / Change Role"}
                </button>
                <div style={{ flex: 1, height: 1, background: C.border }} />
              </div>

              {showPromote && (
                <div style={{ background: "#F0EBE3", border: `1px solid ${C.amber}25`, borderRadius: 12, padding: 16, display: "flex", flexDirection: "column", gap: 14 }}>

                  {promoteDone ? (
                    <div style={{ textAlign: "center", padding: "10px 0" }}>
                      <div style={{ fontSize: 32, marginBottom: 8 }}>🎉</div>
                      <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: C.green }}>Role Updated Successfully!</div>
                      <div style={{ fontSize: 11, color: C.muted, marginTop: 4 }}>Closing…</div>
                    </div>
                  ) : (
                    <>
                      {/* ── Role option chips ── */}
                      <div>
                        <div style={{ fontSize: 9, fontWeight: 700, color: C.dim, fontFamily: MONO, letterSpacing: ".07em", marginBottom: 8 }}>SELECT NEW ROLE</div>
                        <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                          {userRole === "employee" && (
                            <>
                              <button onClick={() => { setPromoteTarget("lead"); setTeamChoice(null); setPromoteErr(""); }} style={chipBtn(promoteTarget === "lead", C.accent)}>👔 Promote to Lead</button>
                              <button onClick={() => { setPromoteTarget("admin"); setTeamChoice(null); setPromoteErr(""); }} style={chipBtn(promoteTarget === "admin", C.amber)}>👑 Promote to Admin</button>
                            </>
                          )}
                          {userRole === "lead" && (
                            <>
                              <button onClick={() => { setPromoteTarget("admin"); setTeamChoice(null); setPromoteErr(""); }} style={chipBtn(promoteTarget === "admin", C.amber)}>👑 Promote to Admin</button>
                              <button onClick={() => { setPromoteTarget("employee"); setTeamChoice(null); setPromoteErr(""); }} style={chipBtn(promoteTarget === "employee", C.red)}>👤 Demote to Employee</button>
                            </>
                          )}
                        </div>
                      </div>

                      {/* ── Promote to Lead: Team selection ── */}
                      {promoteTarget === "lead" && (
                        <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                          <div>
                            <div style={{ fontSize: 9, fontWeight: 700, color: C.dim, fontFamily: MONO, letterSpacing: ".07em", marginBottom: 8 }}>ASSIGN TEAM</div>
                            <div style={{ display: "flex", gap: 8 }}>
                              <button onClick={() => { setTeamChoice("existing"); setNewTeamName(""); setSelMembers(new Set()); }} style={chipBtn(teamChoice === "existing", C.cyan)}>🏢 Existing Team</button>
                              <button onClick={() => { setTeamChoice("new"); setExistingTeamSel(""); }}                          style={chipBtn(teamChoice === "new", C.pink)}>✨ New Team</button>
                            </div>
                          </div>

                          {/* Existing team picker */}
                          {teamChoice === "existing" && (
                            <div>
                              <div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 6 }}>SELECT TEAM</div>
                              {existingTeams.length === 0
                                ? <div style={{ fontSize: 11, color: C.muted, fontFamily: MONO }}>No existing teams found.</div>
                                : <select value={existingTeamSel} onChange={e => setExistingTeamSel(e.target.value)} style={{ ...inp, background: "#FAF7F4" }}>
                                    <option value="">— Choose a team —</option>
                                    {existingTeams.map(t => <option key={t} value={t}>{t}</option>)}
                                  </select>
                              }
                            </div>
                          )}

                          {/* New team builder */}
                          {teamChoice === "new" && (
                            <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                              <div>
                                <div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 5 }}>TEAM NAME</div>
                                <input type="text" placeholder="e.g. Product, Growth…" value={newTeamName} onChange={e => setNewTeamName(e.target.value)} style={inp} />
                              </div>

                              {/* Multi-select employee list */}
                              <div>
                                <div style={{ fontSize: 9, color: C.dim, fontFamily: MONO, marginBottom: 5 }}>
                                  ADD TEAM MEMBERS
                                  <span style={{ color: C.muted, fontWeight: 400, marginLeft: 6 }}>{selMembers.size} selected</span>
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
                                            {/* Checkbox */}
                                            <div style={{ width: 16, height: 16, borderRadius: 4, border: `2px solid ${checked ? C.accent : C.border}`, background: checked ? C.accent : "transparent", flexShrink: 0, display: "flex", alignItems: "center", justifyContent: "center", transition: "all .12s" }}>
                                              {checked && <span style={{ color: "#fff", fontSize: 10, fontWeight: 900, lineHeight: 1 }}>✓</span>}
                                            </div>
                                            <div style={{ flex: 1, minWidth: 0 }}>
                                              <div style={{ fontSize: 12, fontWeight: checked ? 700 : 500, color: checked ? C.text : C.dim }}>{emp.name}</div>
                                              <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{emp.team || "—"} · {emp.pos || emp.role}</div>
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

                              {/* Warning if cross-team members selected */}
                              {crossTeam.length > 0 && newTeamName.trim() && (
                                <div style={{ background: `${C.amber}0D`, border: `1px solid ${C.amber}35`, borderRadius: 8, padding: "10px 13px", fontSize: 11, color: C.amber, lineHeight: 1.6 }}>
                                  ⚠️ <strong>{crossTeam.length} member{crossTeam.length > 1 ? "s" : ""}</strong> ({crossTeam.map(m => m.name).join(", ")}) will be moved from their current team to <strong>"{newTeamName.trim()}"</strong>.
                                </div>
                              )}
                            </div>
                          )}
                        </div>
                      )}

                      {/* ── Confirm for admin or demote (no extra steps) ── */}
                      {(promoteTarget === "admin" || promoteTarget === "employee") && (
                        <div style={{ background: promoteTarget === "admin" ? `${C.amber}0D` : `${C.red}0D`, border: `1px solid ${promoteTarget === "admin" ? C.amber : C.red}30`, borderRadius: 8, padding: "10px 13px", fontSize: 11, color: promoteTarget === "admin" ? C.amber : C.red, lineHeight: 1.6 }}>
                          {promoteTarget === "admin"
                            ? `👑 ${editedUser.name} will be granted Admin access across the entire portal.`
                            : `👤 ${editedUser.name} will be demoted to Employee. Their current team members won't be affected.`}
                        </div>
                      )}

                      {promoteErr && <div style={{ background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red }}>⚠️ {promoteErr}</div>}

                      {/* Confirm button */}
                      {promoteTarget && (
                        <button onClick={doPromote}
                          style={{ padding: "10px 18px", borderRadius: 8, border: "none", background: promoteTarget === "admin" ? `linear-gradient(135deg,${C.amber},#EF4444)` : promoteTarget === "employee" ? C.red : GRAD_ACC, color: "#fff", fontSize: 12, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>
                          {promoteTarget === "lead" ? "🚀 Confirm Promote to Lead" : promoteTarget === "admin" ? "👑 Confirm Promote to Admin" : "👤 Confirm Demote to Employee"}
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

/* ─── CREATE USER PAGE ───────────────────────────────────── */
function CreateUserPage({ role, user, users, setUsers, setPage }) {
  const isAdmin = role === "admin";
  const leads   = users.filter(u => u.role === "lead");
  const emps    = users.filter(u => u.role === "employee");
  const myLead  = users.find(u => u.id === user.id);
  /* ── Dynamic team list: static defaults + any teams created at runtime ── */
  const dynamicTeamOpts = [...new Set([...TEAM_OPTS, ...users.map(u => u.team).filter(Boolean)])].sort();

  /* ── Tab state ── */
  const [activeTab, setActiveTab] = useState("account");

  /* ── New Account form ── */
  const initForm = { name: "", email: "", password: "", newRole: "employee", team: isAdmin ? "" : (myLead?.team || ""), customTeam: "", pos: "", assignedLead: isAdmin ? "" : (user.leadId || "") };
  const [form, setForm] = useState(initForm);
  const [done, setDone] = useState(false);
  const [err,  setErr]  = useState("");
  const [showPw, setShowPw] = useState(false);

  /* ── New Team form ── */
  const initTeam = { teamName: "", leadId: "", memberIds: [] };
  const [teamForm, setTeamForm]   = useState(initTeam);
  const [teamDone, setTeamDone]   = useState(false);
  const [teamErr,  setTeamErr]    = useState("");

  const inp = { width: "100%", padding: "9px 12px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none", boxSizing: "border-box" };
  const lbl = { fontSize: 9, fontWeight: 600, color: C.dim, display: "block", marginBottom: 4, fontFamily: MONO, letterSpacing: ".05em" };

  /* ── Account validation & submit ── */
  const validate = () => {
    if (!form.name.trim()) return "Name is required";
    if (!form.email.trim() || !form.email.includes("@")) return "Valid email required";
    if (!form.password || form.password.length < 6) return "Password min 6 characters";
    if (!form.team) return "Team is required";
    if (form.team === "__custom__" && !form.customTeam.trim()) return "Enter a custom team name";
    if (users.some(u => u.email.toLowerCase() === form.email.toLowerCase())) return "Email already exists";
    if (isAdmin && form.newRole === "employee" && !form.assignedLead) return "Select a lead for this employee";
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
      password: form.password,   // plain text — server will bcrypt-hash it
      role: form.newRole,
      team: isAdmin ? resolvedTeam : (myLead?.team || resolvedTeam),
      pos: form.pos || (form.newRole === "lead" ? `${resolvedTeam} Lead` : "Employee"),
      avatar: getInitials(form.name),
      status: "active",
      leadId: form.newRole === "lead" ? uid : form.assignedLead,
      empId: form.newRole === "employee" ? uid : undefined,
      createdBy: user.id,
      createdAt: new Date().toISOString(),
    };
    try {
      await dbAddUser(newUser);
      /* Add to local state without the plain-text password */
      setUsers(prev => [...prev, { ...newUser, password: "" }]);
      setDone(true); setTimeout(() => { setDone(false); setForm(initForm); }, 1600);
    } catch (ex) {
      setErr(ex.message || "Failed to create user");
    }
  };

  /* ── New Team validation & submit ── */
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

  /* ── Tab bar styles ── */
  const tabStyle = active => ({
    flex: 1, padding: "10px 0", border: "none", borderBottom: `2px solid ${active ? C.accent : "transparent"}`,
    background: "transparent", color: active ? C.accent : C.muted, fontSize: 11, fontWeight: 700,
    fontFamily: MONO, cursor: "pointer", letterSpacing: ".04em", transition: "all .15s"
  });

  return (
    <div style={{ padding: 24, maxWidth: 620, margin: "0 auto" }}>
      {!isAdmin && (
        <div style={{ background: "rgba(59,130,246,.06)", border: `1px solid ${C.accent}20`, borderRadius: 10, padding: "11px 15px", marginBottom: 14, display: "flex", gap: 9 }}>
          <span>👔</span>
          <div>
            <div style={{ fontSize: 11, fontWeight: 600, color: C.accent, marginBottom: 2 }}>Lead Access — Employee creation only</div>
            <div style={{ fontSize: 10, color: C.muted }}>New accounts are automatically assigned to your team ({myLead?.team || ""}).</div>
          </div>
        </div>
      )}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, overflow: "hidden" }}>
        {/* Header */}
        <div style={{ padding: "14px 20px", borderBottom: `1px solid ${C.border}`, background: "linear-gradient(135deg,rgba(59,130,246,.08),rgba(99,102,241,.05))" }}>
          <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A" }}>{isAdmin ? "➕ Create New Account" : "➕ Add Team Member"}</div>
          <div style={{ fontSize: 10, color: C.muted, fontFamily: MONO }}>{isAdmin ? "Create accounts or assemble a new team" : `Adding employee to ${myLead?.team} team`}</div>
        </div>

        {/* ── Tab bar (admin only) ── */}
        {isAdmin && (
          <div style={{ display: "flex", borderBottom: `1px solid ${C.border}`, background: "#F5F1EC" }}>
            <button style={tabStyle(activeTab === "account")} onClick={() => setActiveTab("account")}>👤 NEW ACCOUNT</button>
            <button style={tabStyle(activeTab === "team")}    onClick={() => setActiveTab("team")}>🏢 NEW TEAM</button>
          </div>
        )}

        {/* ══════════════ NEW ACCOUNT TAB ══════════════ */}
        {activeTab === "account" && (
          <div style={{ padding: 20, display: "flex", flexDirection: "column", gap: 14 }}>
            {isAdmin && (
              <div>
                <label style={lbl}>ACCOUNT TYPE *</label>
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
                  {[["lead","👔","Team Lead","Manages their own team"],["employee","👤","Employee","Regular team member"]].map(([r, ic, ti, de]) => (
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
              <div><label style={lbl}>EMAIL *</label><input type="email" placeholder="john@workpulse.io" value={form.email} onChange={e => setForm(f => ({ ...f, email: e.target.value }))} style={inp} /></div>
            </div>
            <div>
              <label style={lbl}>PASSWORD * (min 6 chars)</label>
              <div style={{ position: "relative" }}>
                <input type={showPw ? "text" : "password"} value={form.password} onChange={e => setForm(f => ({ ...f, password: e.target.value }))} style={{ ...inp, paddingRight: 36 }} />
                <button onClick={() => setShowPw(v => !v)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", fontSize: 15, color: C.muted, padding: 0, lineHeight: 1 }}>{showPw ? "🙈" : "👁"}</button>
              </div>
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
              <div>
                <label style={lbl}>TEAM *</label>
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
                        <option disabled style={{ color: C.border }}>──────────</option>
                        <option value="__custom__">✨ Custom Team…</option>
                      </select>
                      {form.team === "__custom__" && (
                        <div style={{ marginTop: 7, position: "relative" }}>
                          <input
                            type="text"
                            autoFocus
                            placeholder="e.g. Marketing, Growth, DevOps…"
                            value={form.customTeam}
                            onChange={e => setForm(f => ({ ...f, customTeam: e.target.value }))}
                            style={{ ...inp, borderColor: form.customTeam.trim() ? C.pink : C.border, paddingLeft: 34 }}
                          />
                          <span style={{ position: "absolute", left: 11, top: "50%", transform: "translateY(-50%)", fontSize: 14, pointerEvents: "none" }}>✨</span>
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
                  : <div style={{ ...inp, color: C.dim, display: "flex", alignItems: "center" }}>{myLead?.team || "—"}</div>
                }
              </div>
              <div><label style={lbl}>POSITION</label><input type="text" placeholder="e.g. Frontend Dev" value={form.pos} onChange={e => setForm(f => ({ ...f, pos: e.target.value }))} style={inp} /></div>
            </div>
            {isAdmin && form.newRole === "employee" && (
              <div><label style={lbl}>ASSIGN TO LEAD *</label>
                <select value={form.assignedLead} onChange={e => setForm(f => ({ ...f, assignedLead: e.target.value }))} style={inp}>
                  <option value="">Select a lead...</option>
                  {leads.map(l => <option key={l.id} value={l.leadId}>{l.name} — {l.team}</option>)}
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
                      {form.team === "__custom__" ? `✨ ${form.customTeam.trim()}` : form.team}
                    </span>
                  )}
                </div>
              </div>
            )}
            {err && <div style={{ background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 7, padding: "9px 12px", fontSize: 11, color: C.red }}>⚠️ {err}</div>}
            <div style={{ display: "flex", gap: 9, marginTop: 2 }}>
              <button onClick={() => setPage("manageusers")} style={{ flex: 1, padding: "11px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>View Users</button>
              <button onClick={submit} disabled={done} style={{ flex: 3, padding: "11px", borderRadius: 8, border: "none", background: done ? C.green : GRAD_ACC, color: "#fff", fontSize: 13, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>
                {done ? "✅  Created!" : `→  Create ${form.newRole === "lead" ? "Lead" : "Employee"}`}
              </button>
            </div>
          </div>
        )}

        {/* ══════════════ NEW TEAM TAB ══════════════ */}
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
                  <option key={l.id} value={l.id}>{l.name} — {l.team}</option>
                ))}
              </select>
              {selectedLead && (
                <div style={{ marginTop: 6, display: "flex", alignItems: "center", gap: 8, padding: "7px 11px", background: "rgba(59,130,246,.07)", borderRadius: 7, border: `1px solid ${C.accent}25` }}>
                  <Avatar initials={selectedLead.avatar || getInitials(selectedLead.name)} index={0} size={28} radius={7} />
                  <div>
                    <div style={{ fontSize: 11, fontWeight: 600, color: "#0A0A0A" }}>{selectedLead.name}</div>
                    <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO }}>{selectedLead.team} · Team Lead</div>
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
                        {checked && <span style={{ fontSize: 10, color: "#fff", lineHeight: 1 }}>✓</span>}
                      </div>
                      <Avatar initials={emp.avatar || getInitials(emp.name)} index={i + 1} size={28} radius={7} />
                      <div style={{ flex: 1 }}>
                        <div style={{ fontSize: 11, fontWeight: 600, color: checked ? C.text : C.dim }}>{emp.name}</div>
                        <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO }}>{emp.pos || "Employee"} · {emp.team || "Unassigned"}</div>
                      </div>
                      {emp.leadId && emp.leadId !== teamForm.leadId && (
                        <span style={{ fontSize: 9, color: C.amber, fontFamily: MONO, background: `${C.amber}22`, border: `1px solid ${C.amber}55`, padding: "2px 7px", borderRadius: 4, fontWeight: 700, letterSpacing: ".03em" }}>
                          ⇄ Reassign
                        </span>
                      )}
                    </div>
                  );
                })}
              </div>
              <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginTop: 5 }}>
                Click to select/deselect · Multiple employees can be selected
              </div>
            </div>

            {/* Summary preview */}
            {selectedLead && teamForm.memberIds.length > 0 && (
              <div style={{ background: "#F5F1EC", border: `1px solid ${C.border}`, borderRadius: 9, padding: "12px 14px" }}>
                <div style={{ fontSize: 10, fontWeight: 600, color: C.accent, fontFamily: MONO, marginBottom: 8 }}>📋 TEAM PREVIEW</div>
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

            {teamErr && <div style={{ background: `${C.red}10`, border: `1px solid ${C.red}30`, borderRadius: 7, padding: "9px 12px", fontSize: 11, color: C.red }}>⚠️ {teamErr}</div>}

            <div style={{ display: "flex", gap: 9 }}>
              <button onClick={() => setPage("manageusers")} style={{ flex: 1, padding: "11px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>View Users</button>
              <button onClick={submitTeam} disabled={teamDone} style={{ flex: 3, padding: "11px", borderRadius: 8, border: "none", background: teamDone ? C.green : GRAD_ACC, color: "#fff", fontSize: 13, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>
                {teamDone ? "✅  Team Created!" : `→  Create Team (${teamForm.memberIds.length} members)`}
              </button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

/* ─── MANAGE USERS PAGE ──────────────────────────────────── */
function ManageUsersPage({ role, user, users, setUsers, setPage }) {
  const isAdmin = role === "admin";
  const [filter, setFilter] = useState("all"); const [q, setQ] = useState("");
  const [delId, setDelId] = useState(null); const [editU, setEditU] = useState(null);
  const visible = useMemo(() => isAdmin ? users.filter(u => u.id !== "admin1") : users.filter(u => u.leadId === user.leadId && u.role === "employee"), [users, isAdmin, user]);
  const rows = useMemo(() => visible.filter(u => (filter === "all" || u.role === filter) && (!q || (u.name + u.email).toLowerCase().includes(q.toLowerCase()))), [visible, filter, q]);
  const inputS = { padding: "7px 11px", borderRadius: 7, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 12, outline: "none" };
  const handleDel = id => {
    const t = users.find(u => u.id === id);
    if (t?.role === "lead" && users.some(u => u.role === "employee" && u.leadId === t.leadId)) { alert("Cannot delete lead with active employees. Remove their employees first."); setDelId(null); return; }
    setUsers(prev => prev.filter(u => u.id !== id)); setDelId(null);
  };
  return (
    <div style={{ padding: 24, display: "flex", flexDirection: "column", gap: 18 }}>
      {isAdmin && (
        <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 14 }}>
          <StatCard icon="👥" label="Total Accounts" value={visible.length}                              sub="Leads + Employees" color={C.accent} />
          <StatCard icon="👔" label="Leads"           value={visible.filter(u => u.role === "lead").length} sub="Team leaders"   color={C.amber} />
          <StatCard icon="👤" label="Employees"       value={visible.filter(u => u.role === "employee").length} sub="Members"   color={C.green} />
          <StatCard icon="✅" label="Active"          value={visible.filter(u => u.status === "active").length} sub="Active now" color={C.cyan} />
        </div>
      )}
      <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, overflow: "hidden" }}>
        <div style={{ padding: "12px 18px", borderBottom: `1px solid ${C.border}`, display: "flex", gap: 9, alignItems: "center", flexWrap: "wrap" }}>
          <div style={{ fontFamily: SYNE, fontSize: 13, fontWeight: 700, color: "#0A0A0A", flex: 1 }}>{isAdmin ? "🔑 All Portal Accounts" : "👥 My Team Members"}</div>
          <input type="text" placeholder="🔍 Search..." value={q} onChange={e => setQ(e.target.value)} style={{ ...inputS, width: 190 }} />
          {isAdmin && (
            <div style={{ display: "flex", gap: 5 }}>
              {[["all","All"],["lead","Leads"],["employee","Emps"]].map(([f, l]) => (
                <button key={f} onClick={() => setFilter(f)} style={{ padding: "5px 10px", borderRadius: 6, border: `1px solid ${filter === f ? C.accent : C.border}`, background: filter === f ? "rgba(59,130,246,.15)" : "transparent", color: filter === f ? C.accent : C.muted, fontSize: 11, fontWeight: 600, cursor: "pointer" }}>{l}</button>
              ))}
            </div>
          )}
          <button onClick={() => setPage("createuser")} style={{ padding: "7px 13px", borderRadius: 7, border: "none", background: GRAD_ACC, color: "#fff", fontSize: 11, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>➕ {isAdmin ? "Create" : "Add Member"}</button>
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
                          <div style={{ fontSize: 11, fontWeight: 600, color: "#0A0A0A", display: "flex", alignItems: "center", gap: 5 }}>
                            {u.name}{isMe && <span style={{ fontSize: 9, padding: "1px 5px", borderRadius: 6, background: `${C.accent}20`, color: C.accent, fontFamily: MONO }}>YOU</span>}
                          </div>
                          <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO }}>{u.email}</div>
                        </div>
                      </div>
                    </td>
                    {isAdmin && <td style={{ padding: "10px 12px" }}><RoleBadge role={u.role} /></td>}
                    <td style={{ padding: "10px 12px", fontSize: 11, color: C.dim }}>{u.team || "—"}</td>
                    <td style={{ padding: "10px 12px", fontSize: 10, color: C.muted, fontFamily: MONO, maxWidth: 120, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{u.pos || "—"}</td>
                    {isAdmin && <td style={{ padding: "10px 12px", fontSize: 11, color: C.muted }}>{asgLead ? asgLead.name : u.role === "lead" ? <span style={{ fontSize: 9, color: C.accent, fontFamily: MONO }}>LEAD</span> : "—"}</td>}
                    <td style={{ padding: "10px 12px" }}><AccBadge status={u.status || "active"} /></td>
                    <td style={{ padding: "10px 12px", fontSize: 9, color: C.muted, fontFamily: MONO, whiteSpace: "nowrap" }}>{u.createdAt ? new Date(u.createdAt).toLocaleDateString("en-US", { month: "short", day: "numeric", year: "2-digit" }) : "System"}</td>
                    <td style={{ padding: "10px 12px" }}>
                      <div style={{ display: "flex", gap: 4 }}>
                        <button onClick={() => setEditU(u)} style={{ padding: "3px 9px", borderRadius: 5, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 10, cursor: "pointer" }}>✏️</button>
                        {!isMe && <button onClick={() => setDelId(u.id)} style={{ padding: "3px 9px", borderRadius: 5, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 10, cursor: "pointer" }}>🗑</button>}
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
        <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.45)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 16 }}>
          <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, padding: 26, maxWidth: 360, width: "100%", textAlign: "center" }}>
            <div style={{ fontSize: 36, marginBottom: 12 }}>🗑️</div>
            <div style={{ fontFamily: SYNE, fontSize: 16, fontWeight: 700, color: "#0A0A0A", marginBottom: 8 }}>Delete Account?</div>
            <div style={{ fontSize: 12, color: C.muted, marginBottom: 20 }}>Delete <strong style={{ color: "#0A0A0A" }}>{users.find(u => u.id === delId)?.name}</strong>? This cannot be undone.</div>
            <div style={{ display: "flex", gap: 9 }}>
              <button onClick={() => setDelId(null)} style={{ flex: 1, padding: "10px", borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.dim, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>Cancel</button>
              <button onClick={() => handleDel(delId)} style={{ flex: 1, padding: "10px", borderRadius: 8, border: "none", background: C.red, color: "#fff", fontSize: 12, fontWeight: 700, fontFamily: SYNE, cursor: "pointer" }}>Delete</button>
            </div>
          </div>
        </div>
      )}
      {editU && <EditUserModal editedUser={editU} users={users} setUsers={setUsers} isAdmin={isAdmin} onClose={() => setEditU(null)} />}
    </div>
  );
}

/* ─── SIDEBAR ─────────────────────────────────────────────── */
function Sidebar({ role, page, setPage, collapsed, setCollapsed, user, onLogout }) {
  const adminMenu = [
    { k: "dashboard",   icon: "⬡",  label: "Dashboard" },
    { k: "teams",       icon: "🏢", label: "Teams" },
    { k: "reports",     icon: "📋", label: "Reports" },
    { k: "analytics",   icon: "📈", label: "Analytics" },
    { k: "_div1" },
    { k: "manageusers", icon: "🔑", label: "Manage Users" },
    { k: "createuser",  icon: "➕", label: "Create User/Team" },
    { k: "_div2" },
    { k: "profile",     icon: "👤", label: "Profile" },
    { k: "settings",    icon: "⚙",  label: "Settings" },
    { k: "_logout" },
  ];
  const leadMenu = [
    { k: "logtime",      icon: "⏱",  label: "Log Time" },
    { k: "dashboard",    icon: "⬡",  label: "Dashboard" },
    { k: "analytics",    icon: "📈", label: "Analytics" },
    { k: "teamreports",  icon: "📊", label: "Team Reports" },
    { k: "_div1" },
    { k: "manageusers",  icon: "🔑", label: "Manage Team" },
    { k: "_div2" },
    { k: "profile",      icon: "👤", label: "Profile" },
    { k: "settings",     icon: "⚙",  label: "Settings" },
    { k: "_logout" },
  ];
  const empMenu = [
    { k: "logtime",    icon: "⏱",  label: "Log Time" },
    { k: "dashboard",  icon: "⬡",  label: "Dashboard" },
    { k: "analytics",  icon: "📈", label: "Analytics" },
    { k: "myreports",  icon: "📋", label: "My Reports" },
    { k: "_div1" },
    { k: "profile",    icon: "👤", label: "Profile" },
    { k: "settings",   icon: "⚙",  label: "Settings" },
    { k: "_logout" },
  ];
  const menus = role === "admin" ? adminMenu : role === "lead" ? leadMenu : empMenu;
  const rg = role === "admin" ? GRAD_ADMIN : role === "lead" ? GRAD_LEAD : GRAD_EMP;

  return (
    <aside style={{ width: collapsed ? 64 : 228, minHeight: "100vh", background: C.sidebar, borderRight: `1px solid ${C.border}`, display: "flex", flexDirection: "column", transition: "width .22s ease", flexShrink: 0, zIndex: 20 }}>
      <div style={{ padding: collapsed ? "16px 12px" : "16px", borderBottom: `1px solid ${C.border}`, display: "flex", alignItems: "center", gap: 8, overflow: "hidden" }}>
        <div style={{ width: 32, height: 32, borderRadius: 8, background: GRAD_ACC, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0, fontSize: 14 }}>⚡</div>
        {!collapsed && <div style={{ overflow: "hidden" }}>
          <div style={{ fontFamily: SYNE, fontSize: 14, fontWeight: 700, color: "#0A0A0A", whiteSpace: "nowrap" }}>WorkPulse</div>
          <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, whiteSpace: "nowrap" }}>Monitoring Portal</div>
        </div>}
        <button onClick={() => setCollapsed(!collapsed)} style={{ marginLeft: "auto", background: "transparent", border: "none", color: C.muted, fontSize: 16, padding: 2, flexShrink: 0, cursor: "pointer" }}>{collapsed ? "›" : "‹"}</button>
      </div>

      <nav style={{ flex: 1, padding: "8px 6px", display: "flex", flexDirection: "column", gap: 2, overflowY: "auto" }}>
        {menus.map(item => {
          if (item.k.startsWith("_div")) return <div key={item.k} style={{ height: 1, background: C.border, margin: "4px 4px" }} />;
          if (item.k === "_logout") return (
            <button key="_logout" onClick={onLogout} title={collapsed ? "Logout" : ""}
              style={{ width: "100%", display: "flex", alignItems: "center", gap: 8, padding: collapsed ? "9px 12px" : "9px 10px", borderRadius: 7, border: "1px solid transparent", background: "transparent", color: C.red, fontSize: 12, fontWeight: 500, textAlign: "left", cursor: "pointer", transition: "all .13s" }}
              onMouseEnter={e => { e.currentTarget.style.background = `${C.red}12`; e.currentTarget.style.borderColor = `${C.red}30`; }}
              onMouseLeave={e => { e.currentTarget.style.background = "transparent"; e.currentTarget.style.borderColor = "transparent"; }}>
              <span style={{ fontSize: 14, flexShrink: 0 }}>⎋</span>
              {!collapsed && <span style={{ whiteSpace: "nowrap" }}>Logout</span>}
            </button>
          );
          const active = page === item.k;
          return (
            <button key={item.k} onClick={() => setPage(item.k)} title={collapsed ? item.label : ""}
              style={{ width: "100%", display: "flex", alignItems: "center", gap: 8, padding: collapsed ? "9px 12px" : "9px 10px", borderRadius: 7, border: `1px solid ${active ? C.accent + "30" : "transparent"}`, background: active ? "rgba(59,130,246,.14)" : "transparent", color: active ? C.accent : C.muted, fontSize: 12, fontWeight: active ? 600 : 400, textAlign: "left", cursor: "pointer", transition: "all .13s", borderLeft: `2px solid ${active ? C.accent : "transparent"}` }}>
              <span style={{ fontSize: 14, flexShrink: 0 }}>{item.icon}</span>
              {!collapsed && <span style={{ whiteSpace: "nowrap", flex: 1 }}>{item.label}</span>}
              {!collapsed && active && <span style={{ width: 5, height: 5, borderRadius: "50%", background: C.accent }} />}
            </button>
          );
        })}
      </nav>

    </aside>
  );
}

/* ─── TOPBAR ─────────────────────────────────────────────── */
function Topbar({ title, subtitle, user, role, notifications, onMarkRead, onMarkAllRead }) {
  const [open, setOpen] = useState(false);
  const unread = notifications.filter(n => !n.read).length;
  const rg = role === "admin" ? GRAD_ADMIN : role === "lead" ? GRAD_LEAD : GRAD_EMP;
  return (
    <header style={{ height: 56, background: C.sidebar, borderBottom: `1px solid ${C.border}`, display: "flex", alignItems: "center", padding: "0 20px", gap: 12, position: "sticky", top: 0, zIndex: 9, flexShrink: 0 }}>
      <div style={{ flex: 1, minWidth: 0 }}>
        <div style={{ fontFamily: SYNE, fontSize: 15, fontWeight: 700, color: "#0A0A0A" }}>{title}</div>
        {subtitle && <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{subtitle}</div>}
      </div>
      <div style={{ position: "relative" }}>
        <button onClick={() => setOpen(!open)} style={{ background: "#FFFFFF", border: `1px solid ${C.border}`, borderRadius: 7, padding: "6px 10px", color: C.dim, fontSize: 14, position: "relative", cursor: "pointer" }}>
          🔔{unread > 0 && <span style={{ position: "absolute", top: 2, right: 2, width: 8, height: 8, borderRadius: "50%", background: C.red, border: `2px solid ${C.sidebar}` }} />}
        </button>
        {open && (
          <div style={{ position: "absolute", right: 0, top: 46, width: 320, background: "#FFFFFF", border: `1px solid ${C.border}`, borderRadius: 12, overflow: "hidden", boxShadow: "0 20px 56px rgba(0,0,0,.6)", zIndex: 100 }}>
            <div style={{ padding: "10px 14px", borderBottom: `1px solid ${C.border}`, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <span style={{ fontSize: 12, fontWeight: 600, color: "#0A0A0A" }}>
                Notifications{unread > 0 && <span style={{ marginLeft: 6, fontSize: 9, background: C.red, color: "#fff", padding: "1px 5px", borderRadius: 8, fontFamily: MONO }}>{unread}</span>}
              </span>
              {unread > 0 && <span style={{ fontSize: 9, color: C.accent, cursor: "pointer", fontFamily: MONO }} onClick={onMarkAllRead}>Mark all read</span>}
            </div>
            <div style={{ maxHeight: 280, overflowY: "auto" }}>
              {notifications.length === 0 && <div style={{ padding: "24px", textAlign: "center", color: C.muted, fontSize: 12 }}>🎉 All caught up!</div>}
              {notifications.map(n => (
                <div key={n.id} onClick={() => { onMarkRead(n.id); setOpen(false); }}
                  style={{ padding: "9px 14px", borderBottom: `1px solid ${C.border}`, background: n.read ? "transparent" : "rgba(59,130,246,.04)", display: "flex", gap: 9, alignItems: "flex-start", cursor: "pointer" }}>
                  <span style={{ fontSize: 14, flexShrink: 0 }}>{n.icon}</span>
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ fontSize: 11, color: "#0A0A0A", lineHeight: 1.4 }}>{n.text}</div>
                    <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO, marginTop: 2 }}>{n.time}</div>
                  </div>
                  {!n.read && <div style={{ width: 6, height: 6, borderRadius: "50%", background: C.accent, marginTop: 3, flexShrink: 0 }} />}
                </div>
              ))}
            </div>
          </div>
        )}
      </div>
      <div style={{ display: "flex", alignItems: "center", gap: 8, flexShrink: 0 }}>
        <div style={{ width: 32, height: 32, borderRadius: 8, background: rg, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 11, fontWeight: 700, color: "#fff" }}>{user.avatar}</div>
        <div>
          <div style={{ fontSize: 11, fontWeight: 600, color: "#0A0A0A" }}>{user.name}</div>
          <div style={{ fontSize: 9, color: C.accent, fontFamily: MONO, textTransform: "capitalize" }}>{role}</div>
        </div>
      </div>
    </header>
  );
}

/* ─── LOGIN PAGE ─────────────────────────────────────────── */
function LoginPage({ onLogin, users }) {
  const [form, setForm] = useState({ email: "", password: "" });
  const [loading, setLoading] = useState(false); const [err, setErr] = useState("");
  const [showPw, setShowPw] = useState(false);
  const DEMO_CREDS = [
    { role: "admin",    icon: "👑", email: "admin@workpulse.io",  password: "Admin123" },
  ];
  const VGL_LOGO = "data:image/jpeg;base64,/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRT/2wBDAQMEBAUEBQkFBQkUDQsNFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBT/wgARCADIAMgDASIAAhEBAxEB/8QAHQABAAICAwEBAAAAAAAAAAAAAAYHBAUBAggDCf/EABoBAQADAQEBAAAAAAAAAAAAAAABAgMFBAb/2gAMAwEAAhADEAAAAfVIAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABopjY9vz/t/t4+oenmCnj9DUezuNts2t2VQRIAAAAAA6w7YUSlfj9Hk6W+jvGX13PsuCR325L74+RHuBvgyzUbu8BjYAAAAABW1k0tw+lJ7Co2ysdJRi4vx7nN+2XFddjpJvtq9/rTNG+QAAAAABxyNXs1LVtgWzxyfdVezsFMRyQd3S8nLhtny4HLqOzjkAAAAr342Q0jz9n3kvFXZ1h6qkxfSWVmlQ4F0d7RS0wmv3iazj12ikdxawp24ioKSAAAAAhsyTFT5dmrq1wbYEGw7FQCkgAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAf/EACUQAAEEAgEDBAMAAAAAAAAAAAQBAgMFAAYREBMwBxIWQBQVcP/aAAgBAQABBQL+QTGQDLMVCOkRcJGQnDkP+peWiUtUQYRtV5vOgkiA6HocxwLZ59YvaSxfc1Mss0ORmtcv0ZSI/f6g6ItM/wBOd77qeo+8fgs9O9I/dTInGEKiQ5HykfmVUahFxIeQGGwKKSNs0e+aS/WydK1GXa7CCCMWFV4QkjvKKNyvn2Sycsmpsb1KGiNHra0eoDlIZFjllLVscI7voXUTorOvPkrpx9iEmRLQRcfchsybYBsZc910YtgXgwcQjfoHV0NgybVZEX4yZjdXKXItTyDXw4cZG2Nvn56cpnPTnFXjOc56c9OenuTOUznwzUr/AJCv5jdjfTESVhlUdLFYoZ3G0r239mPOl5WMnHtRK0xBdfDMqpSATo6fZWvstbsUcTci1Jwrv0y/GiK7s7JX1c6t8rrQSMwg2EVcdK1j1ejc78fe+mXQSFWEGi9gcvSmktm0uOSGbWJx7mx12WyIqdceBa/1H//EACURAAEDAgUEAwAAAAAAAAAAAAEAAhEDBBASEyEwIjFQUTJBQv/aAAgBAwEBPwHxmoTuAtQjchTxOpaY6+/pOGQ5gmjOcxRQ4LBjXVd1eW9Q1C8CQtN/pC2rH8wnU2s7mTwtcWmQhf1gjfVj9p1R7/keKMYwhRwwo83/AP/EACgRAAEDAgUDBAMAAAAAAAAAAAEAAgMEEQUSEyFBMDEyFCBQYSKR0f/aAAgBAgEBPwH4toLjYJ2HsjcxkkliU3DmSPeyOS5CLCDlRBHfosqNd1ouw5/ip5mVsfpp+/BVRK2hj9PD5clNFypDfboYvI9kFm8rDKyEQiJxsQteIb5x+06vpgfyfc/W6bPJL4tyj76L2NkGVwuE7CaZ3CbhVK3i6jhji8G26OdapWY8LNstQrPyhJbZahTnZveDbstRy1HLObW+a//EADwQAAECBAMEBQkGBwAAAAAAAAECAwAEERIhMUEFExQiMkBRYZEQIyQwM0JxgdFDUmJwksEgNGNysbLC/9oACAEBAAY/AvygAdfbaJ0WoCAXXUNg5XqpWDunm3KZ2qrSChqYadUNELBPVZidLSnt0mtiNYSuafShyYWE3rwSgfSGJuVfenW5doIcS4alIGo7ofnJp52UbmGi22ls0KgdT3QpUrMJU9LOEBxvoqiWnN2qWU6m7dq0ipCVJ7YooW9S3PtFn3B+8K2hIo9BUedA+yP0hvZO0XObosPK1/CYXsnZ66PkUecT7g+6O+BtCdR6C2eVB+1P08iq+RNc6evqcBAlZHCubsWpxPvKOajCm3EhaFChScjHFyoKtnrOH9I9kFx64STZq85qo9kIZaQG20C1KRoPJQdERerLQdQ4VBokdPviYX7+A8rjD6A40sUUlWsNysq2GmUZCMTj2RgKJgBarnNE9Rfu1NwjeIx7UnWOZRaV2KEfzLf6o9ug/Ax7VR7m0xbKyanVdqsY9Jf4dH3Gs/GKNppXM6nqNHRiMlDMR5p5Kh+LCPc/VGKmx8485MfJKY6G8P4zFEpCR2DqWf8ABj6jOM/VOFLKVSE4lLj+GS0HDxw8DDM7unTKO3yy0WnlSOiqnxr+qNns8G4laeLv8zWl1bf2ja3o6kOObOaatCL7lgGoCvDGJCYlWXbJEt+ZCCCsKFF4dw/xD9GUnZ0zZMqqMnE4U+fKfkYEwtkzEpwxQ2LLwhyuqe8awzMObPW0TINtWtt4IXd0a9wpGzGyytG0mJm+YmCOknG43a17PpCpng3KBp4FNlprvSUf3VB+UbS2c6w7M0mG3WVhBVcCpKl+HN4xNIZlnVLVQIbKMTzDSJaYRJOltqWfRi1meW3/AKjZTLjbjspKTdWsCTuyg4q+BIEAcCriuNrTdc1m/u/1hTjUoeGDLYFrFwKgsmgOnxiXDMquWmEbQW8p4ps81eTTvqKYeuEqqYbTMH7MnGEhxdpUCQM8s/IhJPMvKMSBpG6vG8tvt1p29Ucd4kJl3FtOKaDfNVGI5q/tG6E4MlJKt0eYEAV6WeGcPDisFO3IQtuqUp5jZnjisnw7IdQl8IW4V1c3dTQt2AZ6ZxKOSzba5Vt0uUpaEVVUjPCndnDrjs02cAltBZ5aBYVRePNl3QhZJMuw0KV99ylLgNKJ5fzS/8QAKRABAAIBAwMDAwUBAAAAAAAAAQARITFBUWFxgUCRobHB8BAwcOHx0f/aAAgBAQABPyH+IM1aBK+81BOg8Fxoo5g/JULEVpEdh9LpuO1uzwcuxLK/Vtmg6CUOXKI/zbRfFKf8xDeNg0q6cPcYpzND+KdTozsoAhqwd9vRWFK+c2PoO8Qi2s+77/iZANa++54fEAQsv/uG/H0Twxa/ZvzpzAABQaBHfRVfoQNAX++5QAtXacXY/G6dOsz7XPlBj6DG2DqJNWKYy8t44fxTiwl5VXl3dvaGauHQGhAZWg3Z4luscBoZTf0GJ5jTdsSlgR4TP54/VQPyrBD7nQ57q7s3E4NZ/wAIMIg+hl9vQ1Adc5GYQhxpBD/MsD3IPZ7KE63uSo0Tk37tROsz/QSvR4c/oiS21Oe4+hP9qSD7oAqiLi/46Rv5M/abn5Ldler57PjSBjPQaPQU5Jc6SUNyXKckA2gOspespdWXxBHRuUN4obynJLOZ0HvLtnvAOiP7N9UqjozviREpkeorTROXHRDUNGVX/PdHbxCCu5PXlEX5tpq6moSIpTadlTQJUnRn4eSEKJlZ8oZcBwp0uX9NmbhycmS1jxNM5VlvQJQOzBB0ezsEFXkKxIoxB4LApu+hGeg44sm4MOtS2f3fIUVWLoF/cso4FzEU7VW84ZlbjVqa+q0/p0mvDdUFwB0nR4mMxOs8pscfKq/erjlVVXkPMGvSYpKbOLJZK6yIac0X4hYmKBWsrRECxep3a8L9Ii9dyaU6YoXGqu52WIvfC7uJWtmY1+AUZqzSWr4EipDm5Ord7wPsmqhg1UFlGzSBAzra0VE02h0Q4aLoF6kVCYO1cfyl/9oADAMBAAIAAwAAABDzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzv0Hzfzzzzzzz6ho76zzzzzzzzrjCvZzzzzzzzDAEdzzTzzzzzwy07a1B653zzzzzz+673zzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzz/8QAIhEAAgEDAwUBAAAAAAAAAAAAAREAIUFxEDAxIFBRkaHR/9oACAEDAQE/EO1koMwAGgEIAoDETgIPGyrNJcXZPjHOIWw3hLTaEhBVdhitDGYaMTxVUj6A/RgxhHk0H2fCTj3+POyDHREFIkHIlLCYAhlnOTsrQoq6FqALrTiRIhz3r//EACcRAQABAgQFBQEBAAAAAAAAAAERACExQVFxMGGB0fBQkaGx8SDB/9oACAECAQE/EPSxZytitvobe862rayG07zrakKxGKVgcBYu1M3bTknTVvgc6nDbufv2c6m/dufumhzp6hQMuADsiheUNutBhnY2GWZmrWB0d6YstlJL0msYdXE9C/um3BQmTJpaRGz3mnJXuX/IoeC2HBlmZR58e1cryZoYgZefNDIJlFKCJjS5IYM/XakEDy/elp6/NK5f7W+l+ZoDFmtk9a//xAAoEAEBAAIBAwMDBAMAAAAAAAABEQAhMUFRYUBxgZGhwRAwcLHR4fD/2gAIAQEAAT8Q/iAYTRYWUEUuJzWG67JF+MKqYqw8NGcPOLwIfAxVCA69KJ3ULVQVOFR6AvTL8bFiC7F0fK1XFYJ1lkenWnyqWCW80FsxLYV1zdSwipcyQ8KieX3wGSw1VSnCypqgzeEbYlRPfesdvqF2vx6KIhEISzbWofLoPGQrKJrdOtHT1MdJgkwBwBwK9g3PLcuiqAFTkOA5HBhtwrfaJB3Hvm3UdkA2MAIB2Mgqpgeq6P0qLArvP33XuTgDlXG4loHB+CPk9JrDpq271ifjph0cHlohpEZMUV3cqNOVT/W7BwV/bajlmvP0DXaGfIhTIB2DAjGqkDJNhOXV3xd+gG13fHoGbUkuUFfAR93xi20C7rX3T9VarnHNifnk5Me0BdSrVNoqq7cMTte//TAQttHHvXrm8746+Q7nl17YNBk8PoDzmT4FSe3HxgyJ/TG9ns9Me3fLIfAJPeZqoeQ/ty18Z+AOODyGH/bjHKS6XHlCH1MHUW0hnZF+5wkm49f3fb6FA7ava7PU8NMWunwj5KP2yYj7iwMm93+pgtUd/wAg/GRz3XD6J9mcQahL4PQJ2lOd8ZHc74JOp5MXIknIvGAZEbx5zn6THeeWFKGCQBeZcHZYla2Zwp7G4gqA4q4JUB3XE0ElLtyQMR4bziP+Ngwi3iDE3Qdm/skSNGBaK5m/cTlqeszoctwQIqnec7yvGiIgCdh0rOGkH4itXgN2sK3R5WSmuigtFkDlMZUpZgztlqfctyxMzCE9p4IOAvJUr0WXlEAJ0EWkKnQ939ph6VSh4EWJwZ3O2DoQUqZyGyq1UAW2aheMPotleSzSUQoeSlfqHmzuhFA66DJLwYTVpKpEi/BTgX422UcDlZyA9hiMs9cZ0gLrQ1pgXCiI3ookEjKI/eHKMS1FEPKBQ5Y4Pdp7zgBXle+JFUDy4+wBGEiqE0HmfXCqtDCAC9VQDqoY6QoXACjsQXzlO/o1F65UcajOLYIJbjtsM0DBQ1YhuQxAIgrsaRkIIpRBXI03pCUM5dkNK4Re6RZRDWsJoir7CQtq3dPDrWuU2lZVbQmF4ApT/KP/2Q==";
  const inp = { width: "100%", padding: "10px 13px", borderRadius: 8, border: `1px solid ${C.border}`, background: "#FAF7F4", color: "#0A0A0A", fontSize: 13, outline: "none", boxSizing: "border-box" };

  const login = async () => {
    setErr("");
    if (!form.email.trim() || !form.password.trim()) { setErr("Enter email and password"); return; }
    setLoading(true);
    try {
      const { user: found } = await dbServerLogin(form.email.trim(), form.password.trim());
      if (found) onLogin(found);
      else { setErr("Invalid email or password."); setLoading(false); }
    } catch (e) {
      setErr(e.message || "Invalid email or password.");
      setLoading(false);
    }
  };

  return (
    <div style={{ minHeight: "100vh", display: "flex", background: C.bg }}>
      <div style={{ flex: 1, display: "flex", flexDirection: "column", justifyContent: "center", alignItems: "center", padding: "40px 44px", background: "linear-gradient(135deg,#F0EBE3,#E8E0D8)", borderRight: `1px solid ${C.border}` }}>
        <div style={{ maxWidth: 400, width: "100%" }}>
          {/* Brand header with VGL logo */}
          <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 42 }}>
            <div style={{ width: 42, height: 42, borderRadius: 11, background: GRAD_ACC, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 19, flexShrink: 0 }}>⚡</div>
            <div>
              <div style={{ fontFamily: SYNE, fontSize: 20, fontWeight: 800, color: "#0A0A0A" }}>WorkPulse</div>
              <div style={{ fontSize: 9, color: C.muted, fontFamily: MONO }}>Employee Monitoring Portal</div>
            </div>
            <div style={{ marginLeft: "auto", display: "flex", alignItems: "center", gap: 8 }}>
              <div style={{ width: 1, height: 36, background: C.border }} />
              <div style={{ background: "#fff", borderRadius: 8, padding: "3px 7px", display: "flex", alignItems: "center", justifyContent: "center" }}>
                <img src={VGL_LOGO} alt="Vaibhav Global Limited" style={{ height: 34, width: "auto", objectFit: "contain", display: "block" }} />
              </div>
            </div>
          </div>
          <div style={{ fontFamily: SYNE, fontSize: 26, fontWeight: 800, color: "#0A0A0A", marginBottom: 6 }}>Welcome back</div>
          <div style={{ fontSize: 13, color: C.muted, marginBottom: 28 }}>Sign in to your dashboard</div>

          <div style={{ marginBottom: 12 }}>
            <div style={{ fontSize: 9, fontWeight: 600, color: C.dim, marginBottom: 5, fontFamily: MONO, letterSpacing: ".05em" }}>EMAIL</div>
            <input type="email" placeholder="Enter your email" value={form.email} onChange={e => setForm(p => ({ ...p, email: e.target.value }))} style={inp} onKeyDown={e => e.key === "Enter" && login()} />
          </div>
          <div style={{ marginBottom: 12 }}>
            <div style={{ fontSize: 9, fontWeight: 600, color: C.dim, marginBottom: 5, fontFamily: MONO, letterSpacing: ".05em" }}>PASSWORD</div>
            <div style={{ position: "relative" }}>
              <input type={showPw ? "text" : "password"} placeholder="••••••••" value={form.password} onChange={e => setForm(p => ({ ...p, password: e.target.value }))} style={{ ...inp, paddingRight: 36 }} onKeyDown={e => e.key === "Enter" && login()} />
              <button onClick={() => setShowPw(v => !v)} style={{ position: "absolute", right: 9, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", fontSize: 15, color: C.muted, padding: 0, lineHeight: 1 }}>{showPw ? "🙈" : "👁"}</button>
            </div>
          </div>

          {err && <div style={{ background: "rgba(239,68,68,.1)", border: `1px solid ${C.red}40`, borderRadius: 7, padding: "8px 12px", fontSize: 11, color: C.red, marginBottom: 12 }}>⚠️ {err}</div>}
          <button onClick={login} disabled={loading}
            style={{ width: "100%", padding: "12px", borderRadius: 9, border: "none", background: loading ? C.border : GRAD_ACC, color: "#fff", fontSize: 14, fontWeight: 700, fontFamily: SYNE, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", gap: 8, marginTop: 4 }}>
            {loading ? "Signing in..." : "→  Sign In"}
          </button>

          <div style={{ marginTop: 20, background: "rgba(99,102,241,.06)", border: `1px solid ${C.accent2}25`, borderRadius: 9, padding: "10px 14px" }}>
            <div style={{ fontSize: 10, fontWeight: 600, color: C.accent2, fontFamily: MONO, marginBottom: 4 }}>🔐 Access Policy</div>
            <div style={{ fontSize: 10, color: C.muted, lineHeight: 1.6 }}>Accounts are managed by Admins and Team Leads.</div>
          </div>
        </div>
      </div>

      <div style={{ flex: "0 0 40%", display: "flex", flexDirection: "column", justifyContent: "center", alignItems: "center", padding: 44, background: C.bg }}>
        <div style={{ maxWidth: 340, textAlign: "center" }}>
          <div style={{ fontSize: 68, marginBottom: 18 }}>📊</div>
          <div style={{ fontFamily: SYNE, fontSize: 24, fontWeight: 800, color: "#0A0A0A", marginBottom: 12, lineHeight: 1.2 }}>Monitor. Track.<br />Grow Together.</div>
          <div style={{ fontSize: 13, color: C.muted, lineHeight: 1.8, marginBottom: 28 }}>Unified portal for daily report tracking, team monitoring, and missing-report alerts.</div>
          <div style={{ display: "flex", gap: 7, justifyContent: "center", flexWrap: "wrap" }}>
            {[["📋","Daily Reports"],["⚠️","Missing Alerts"],["📈","Analytics"],["🔐","Secure Access"]].map(([ic, lb]) => (
              <div key={lb} style={{ padding: "6px 12px", borderRadius: 16, border: `1px solid ${C.border}`, fontSize: 11, color: C.dim, display: "flex", alignItems: "center", gap: 5, background: C.card }}>
                <span>{ic}</span><span>{lb}</span>
              </div>
            ))}
          </div>
        </div>
      </div>
    </div>
  );
}

/* ─── APP ─────────────────────────────────────────────────── */
export default function App() {
  const [user, setUser] = useState(null);
  const [role, setRole] = useState(null);
  const [page, setPage] = useState("dashboard");
  const [collapsed, setCollapsed] = useState(false);
  const [users, setUsers] = useState(INITIAL_USERS);
  const [reports, setReports] = useState(INITIAL_REPORTS);
  const [readIds, setReadIds] = useState(new Set());
  const [toast, setToast] = useState(null);

  /* ── SQL row-count badge ── */
  const [csvRows, setCsvRows] = useState(0);

  /* ── On mount: load users from SQL, then load reports ── */
  useEffect(() => {
    dbLoadUsers().then(dbUsers => {
      const activeUsers = dbUsers.length > 0 ? dbUsers : [];
      if (dbUsers.length > 0) setUsers(dbUsers);
      /* No auto-seeding — users are created only by admins/leads via the portal */
      return dbLoadReports(activeUsers);
    }).then(loaded => {
      if (loaded.length > 0) setReports(loaded);
      return dbGetRowCount();
    }).then(setCsvRows).catch(console.warn);
  }, []);

  /* ── Auto-sync non-password user edits (profile/team/status) to SQL ──
     Skip the very first render (initial load from DB) to avoid a
     pointless round-trip that could overwrite data we just loaded.    */
  const isFirstSync   = useRef(true);
  const skipNextSync  = useRef(false);   // set true before a rename setUsers to avoid overwriting DB
  useEffect(() => {
    if (isFirstSync.current)  { isFirstSync.current = false; return; }
    if (skipNextSync.current) { skipNextSync.current = false; return; }
    dbSyncUsers(users).catch(console.warn);
  }, [users]);

  const addReport = useCallback(async data => {
    const report = {
      id: `r${Date.now()}`,
      date: DEMO_TODAY,
      submittedAt: new Date().toISOString(),
      ...data,
      email: data.email || "",          // ensure email always present
    };
    setReports(prev => [...prev, report]);

    /* ── insert to SQL and show toast based on actual result ── */
    try {
      const result = await dbAddReport(report);
      /* Store the DB integer PK so this report can be edited / deleted later */
      if (result.dbId) {
        setReports(prev => prev.map(r => r.id === report.id ? { ...r, dbId: result.dbId } : r));
      }
      setCsvRows(result.count || 0);
      setToast({ msg: "✅ Report submitted & saved to database!", type: "success" });
    } catch (err) {
      console.error("[WorkPulse] DB insert failed:", err);
      setToast({ msg: "⚠️ Report saved in session but database write failed. Is the server running?", type: "error" });
    }
    setTimeout(() => setToast(null), 3500);
  }, []);

  /* editReport — updates an existing report by id with partial data */
  const editReport = useCallback((id, data) => {
    setReports(prev => {
      const target = prev.find(r => r.id === id);
      if (target) dbUpdateReport(target, data).catch(console.warn);
      return prev.map(r => r.id === id ? { ...r, ...data } : r);
    });
    setToast({ msg: "Report updated successfully!", type: "success" });
    setTimeout(() => setToast(null), 2500);
  }, []);

  /* deleteReport — removes report from state AND from SQL */
  const deleteReport = useCallback((id) => {
    setReports(prev => {
      const target = prev.find(r => r.id === id);
      if (target) dbDeleteReport(target).then(() => dbGetRowCount().then(setCsvRows)).catch(console.warn);
      return prev.filter(r => r.id !== id);
    });
    setToast({ msg: "🗑 Report deleted successfully!", type: "success" });
    setTimeout(() => setToast(null), 2500);
  }, []);

  const handleDownloadCSV = () => dbDownloadCSV();
  const handleClearCSV = () => {
    dbClearTimelog().then(() => { setCsvRows(0); setToast({ msg: "Time log cleared.", type: "success" }); setTimeout(() => setToast(null), 2500); });
  };

  const rawNotifs = useMemo(() => generateNotifs(reports, users, role, user), [reports, users, role, user]);
  const notifications = rawNotifs.map(n => ({ ...n, read: readIds.has(n.id) }));
  const markRead = id => setReadIds(p => new Set([...p, id]));
  const markAllRead = () => setReadIds(new Set(rawNotifs.map(n => n.id)));

  const handleLogin = u => { setUser(u); setRole(u.role); setPage(u.role === "employee" || u.role === "lead" ? "logtime" : "dashboard"); };
  const handleLogout = () => { setUser(null); setRole(null); setPage("dashboard"); setReadIds(new Set()); };

  if (!user) return <LoginPage onLogin={handleLogin} users={users} />;

  const meta = PAGE_META[page] || PAGE_META.dashboard;

  const renderPage = () => {
    switch (page) {
      case "dashboard":
        if (role === "admin") return <AdminDashboard user={user} reports={reports} users={users} />;
        if (role === "lead")  return <LeadDashboard user={user} reports={reports} addReport={addReport} editReport={editReport} />;
        return <EmployeeDashboard user={user} reports={reports} addReport={addReport} editReport={editReport} />;
      case "employees":    return <EmployeesPage user={user} role={role} users={users} setUsers={setUsers} setPage={setPage} />;
      case "myteam":       return <EmployeesPage user={user} role={role} users={users} setUsers={setUsers} setPage={setPage} />;
      case "teams":        return <TeamsPage reports={reports} users={users} setUsers={setUsers} role={role} skipNextSync={skipNextSync} />;
      case "reports":      return <OrgReportsPage reports={reports} users={users} csvRows={csvRows} onDownloadCSV={handleDownloadCSV} onClearCSV={handleClearCSV} />;
      case "teamreports":  return <TeamReportsPage user={user} reports={reports} users={users} />;
      case "myreports":    return <MyReportsPage user={user} reports={reports} editReport={editReport} deleteReport={deleteReport} />;
      case "logtime":      return <LogTimePage user={user} addReport={addReport} />;
      case "analytics":    return <AnalyticsPage role={role} user={user} reports={reports} users={users} />;
      case "profile":      return <ProfilePage user={user} role={role} />;
      case "settings":     return <SettingsPage user={user} role={role} users={users} setUsers={setUsers} setUser={setUser} />;
      case "createuser":   return <CreateUserPage role={role} user={user} users={users} setUsers={setUsers} setPage={setPage} />;
      case "manageusers":  return <ManageUsersPage role={role} user={user} users={users} setUsers={setUsers} setPage={setPage} />;
      default:
        if (role === "admin") return <AdminDashboard user={user} reports={reports} users={users} />;
        if (role === "lead")  return <LeadDashboard user={user} reports={reports} addReport={addReport} editReport={editReport} />;
        return <EmployeeDashboard user={user} reports={reports} addReport={addReport} editReport={editReport} />;
    }
  };

  return (
    <div style={{ display: "flex", minHeight: "100vh", background: C.bg, fontFamily: "'DM Sans', system-ui, sans-serif", color: "#0A0A0A" }}>
      <style>{`*,*::before,*::after{box-sizing:border-box;margin:0;padding:0;}body{background:#F8F5F0;color:#1E1A16;overflow-x:hidden;}::-webkit-scrollbar{width:4px;height:4px;}::-webkit-scrollbar-track{background:#EDE8E2;}::-webkit-scrollbar-thumb{background:#C8BEB5;border-radius:4px;}input,select,textarea,button{font-family:inherit;}button{cursor:pointer;}input[type="date"]{color-scheme:light;color:#0A0A0A;}::-webkit-calendar-picker-indicator{filter:brightness(0);opacity:0.7;cursor:pointer;}`}</style>
      <Sidebar role={role} page={page} setPage={setPage} collapsed={collapsed} setCollapsed={setCollapsed} user={user} onLogout={handleLogout} />
      <div style={{ flex: 1, display: "flex", flexDirection: "column", minWidth: 0, overflow: "hidden" }}>
        <Topbar title={meta.title} subtitle={meta.subtitle} user={user} role={role} notifications={notifications} onMarkRead={markRead} onMarkAllRead={markAllRead} />
        <main style={{ flex: 1, overflowY: "auto", background: C.bg }}>
          {renderPage()}
        </main>
      </div>
      {toast && (
        <div style={{ position: "fixed", bottom: 20, right: 20, padding: "10px 16px", borderRadius: 8, border: "1px solid", fontSize: 11, fontWeight: 600, zIndex: 999, fontFamily: MONO, color: "#0A0A0A", background: toast.type === "error" ? "#4C1D1D" : "#14532D", borderColor: toast.type === "error" ? C.red : C.green, boxShadow: "0 8px 24px rgba(0,0,0,.5)" }}>
          {toast.type === "error" ? "❌" : "✅"} {toast.msg}
        </div>
      )}
    </div>
  );
}