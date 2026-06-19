require("dotenv").config();
const express     = require("express");
const sql         = require("mssql");
const cors        = require("cors");
const bcrypt      = require("bcrypt");
const crypto      = require("crypto");
const compression = require("compression");
const rateLimit   = require("express-rate-limit");  // npm i express-rate-limit

const SALT_ROUNDS = 12;   // increased from 10 for stronger hashing

/* Pre-computed bcrypt hash (cost = SALT_ROUNDS) used as a constant-time
   decoy when an email isn't found at login. Comparing the supplied password
   against this makes the "unknown email" path take the same time as the
   "real email, wrong password" path — defeats username enumeration by timing. */
const DUMMY_PW_HASH = bcrypt.hashSync("workpulse-decoy-not-a-real-password", SALT_ROUNDS);

const app  = express();
const PORT = process.env.PORT || 0000;

/* ══════════════════════════════════════════════════════════════
   AUTH TOKENS  —  dependency-free, HMAC-SHA256 signed (JWT-style)
   ──────────────────────────────────────────────────────────────
   Issued at login, verified on every /api request. Fixes the
   "Improper Access Control" finding: identity is now enforced at
   the service layer, not just the UI.
   ══════════════════════════════════════════════════════════════ */
const TOKEN_TTL_MS = 12 * 60 * 60 * 1000;   // 12-hour sessions

const JWT_SECRET = (() => {
  const fromEnv = process.env.JWT_SECRET || "";
  if (fromEnv && fromEnv.length >= 32 && fromEnv !== "change-me-to-a-long-random-secret-at-least-32-chars-please") {
    return fromEnv;
  }
  /* Fail safe, not closed: generate a strong ephemeral secret so the
     server still starts in dev. Tokens won't survive a restart — set a
     real JWT_SECRET in .env to make sessions persistent. */
  console.warn("[WorkPulse] ⚠️  JWT_SECRET is unset/placeholder. Using a random ephemeral secret — all users will be logged out on every server restart. Set JWT_SECRET in .env for production.");
  return crypto.randomBytes(48).toString("hex");
})();

const b64url = buf =>
  Buffer.from(buf).toString("base64").replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");

function signToken(payload) {
  const body = b64url(JSON.stringify({ ...payload, exp: Date.now() + TOKEN_TTL_MS }));
  const sig  = b64url(crypto.createHmac("sha256", JWT_SECRET).update(body).digest());
  return `${body}.${sig}`;
}

function verifyToken(token) {
  if (!token || typeof token !== "string" || token.indexOf(".") === -1) return null;
  const [body, sig] = token.split(".");
  if (!body || !sig) return null;
  const expected = b64url(crypto.createHmac("sha256", JWT_SECRET).update(body).digest());
  const a = Buffer.from(sig), b = Buffer.from(expected);
  if (a.length !== b.length || !crypto.timingSafeEqual(a, b)) return null;   // constant-time
  let payload;
  try {
    payload = JSON.parse(Buffer.from(body.replace(/-/g, "+").replace(/_/g, "/"), "base64").toString());
  } catch (_) { return null; }
  if (!payload || typeof payload.exp !== "number" || Date.now() > payload.exp) return null;
  return payload;   // { id, email, role, leadId, name, exp }
}

/* Verify the Bearer token and attach req.auth. Used by the global guard. */
function authMiddleware(req, res, next) {
  const hdr   = req.headers["authorization"] || "";
  const token = hdr.startsWith("Bearer ") ? hdr.slice(7) : null;
  const payload = verifyToken(token);
  if (!payload) return res.status(401).json({ error: "Authentication required. Please sign in again." });
  req.auth = payload;
  next();
}

/* Role gate — use inside a route after authMiddleware has run. */
function requireRole(...roles) {
  return (req, res, next) => {
    if (!req.auth || !roles.includes(req.auth.role)) {
      return res.status(403).json({ error: "You don't have permission to perform this action." });
    }
    next();
  };
}

/* Lowercased set of emails a lead is allowed to see/manage: their team + self. */
async function leadScopeEmails(p, auth) {
  const team = await p.request()
    .input("LeadID", sql.VarChar(20), auth.id)
    .query(`SELECT Email FROM WorkPulse_Users WHERE Lead_ID = @LeadID`);
  const emails = team.recordset.map(r => (r.Email || "").toLowerCase());
  emails.push((auth.email || "").toLowerCase());
  return emails;
}

/* Authorize a mutation (update/delete) on a single timelog row by PK.
   Allowed: the row's owner, any admin, or the owner's lead.
   Returns { error, status } on denial, or { ok:true, row } when permitted. */
async function assertCanModifyTimelog(p, auth, rowId) {
  const found = await p.request()
    .input("ID", sql.Int, parseInt(rowId))
    .query(`SELECT ID, Email_ID FROM WorkPulse_TimeLog WHERE ID = @ID`);
  const row = found.recordset[0];
  if (!row) return { error: "Report not found", status: 404 };

  const ownerEmail = (row.Email_ID || "").toLowerCase();
  if (auth.role === "admin") return { ok: true, row };
  if (ownerEmail === (auth.email || "").toLowerCase()) return { ok: true, row };

  if (auth.role === "lead") {
    const team = await leadScopeEmails(p, auth);
    if (team.includes(ownerEmail)) return { ok: true, row };
  }
  return { error: "You don't have permission to modify this report.", status: 403 };
}

/* ══════════════════════════════════════════════════════════════
   SECURITY HARDENING
   ══════════════════════════════════════════════════════════════ */

/* ── 1. Disable fingerprinting ── */
app.disable("x-powered-by");

/* ── 2. Security headers (equivalent to helmet) ── */
app.use((req, res, next) => {
  /* Prevent MIME-type sniffing */
  res.setHeader("X-Content-Type-Options", "nosniff");
  /* Block iframes (clickjacking) */
  res.setHeader("X-Frame-Options", "DENY");
  /* XSS filter for legacy browsers */
  res.setHeader("X-XSS-Protection", "1; mode=block");
  /* Only send origin as referrer */
  res.setHeader("Referrer-Policy", "strict-origin-when-cross-origin");
  /* Strict HTTPS in production */
  if (process.env.NODE_ENV === "production") {
    res.setHeader("Strict-Transport-Security", "max-age=31536000; includeSubDomains; preload");
  }
  /* Content Security Policy */
  res.setHeader("Content-Security-Policy",
    "default-src 'self'; " +
    "script-src 'self' 'unsafe-inline' 'unsafe-eval' https://challenges.cloudflare.com; " +
    "style-src 'self' 'unsafe-inline' https://challenges.cloudflare.com; " +
    "img-src 'self' data: blob:; " +
    "font-src 'self' data:; " +
    "connect-src 'self' http://localhost:* https://timezen.vglgroup.com https://challenges.cloudflare.com; " +
    "frame-src https://challenges.cloudflare.com; " +
    "frame-ancestors 'none'; base-uri 'self'; form-action 'self'"
  );
  /* Restrict browser features */
  res.setHeader("Permissions-Policy",
    "camera=(), microphone=(), geolocation=(), payment=(), usb=(), magnetometer=(), gyroscope=()"
  );
  /* Prevent caching of sensitive API responses */
  if (req.path.startsWith("/api/")) {
    res.setHeader("Cache-Control", "no-store, no-cache, must-revalidate, private");
    res.setHeader("Pragma", "no-cache");
  }
  next();
});

/* ── 3. HTTPS redirect in production ── */
if (process.env.NODE_ENV === "production") {
  app.use((req, res, next) => {
    if (req.headers["x-forwarded-proto"] && req.headers["x-forwarded-proto"] !== "https") {
      return res.redirect(301, `https://${req.hostname}${req.url}`);
    }
    next();
  });
}

/* ── 4. Input sanitization — strip HTML/script tags from all string inputs ── */
function sanitizeStr(str) {
  if (typeof str !== "string") return str;
  return str
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/javascript:/gi, "")
    .replace(/on\w+\s*=/gi, "")        // strip inline event handlers
    .replace(/data:\s*text\/html/gi, "") // block data:text/html URIs
    .trim();
}
function sanitizeBody(obj) {
  if (!obj || typeof obj !== "object") return obj;
  const clean = {};
  for (const [k, v] of Object.entries(obj)) {
    if (typeof v === "string") clean[k] = sanitizeStr(v);
    else if (Array.isArray(v)) clean[k] = v.map(item =>
      typeof item === "object" ? sanitizeBody(item) : typeof item === "string" ? sanitizeStr(item) : item
    );
    else if (typeof v === "object" && v !== null) clean[k] = sanitizeBody(v);
    else clean[k] = v;
  }
  return clean;
}
app.use((req, res, next) => {
  if (req.body && typeof req.body === "object") req.body = sanitizeBody(req.body);
  next();
});

/* ── 5. Request timeout — kill requests that hang > 30s ── */
app.use((req, res, next) => {
  res.setTimeout(30000, () => {
    if (!res.headersSent) res.status(408).json({ error: "Request timeout" });
  });
  next();
});

/* ── 6. Block suspicious paths (path traversal, PHP probes, etc.) ── */
app.use((req, res, next) => {
  const suspicious = /(\.\.|%2e%2e|\.php|\.asp|\.env|\/wp-|\/admin|\/cgi-bin)/i;
  if (suspicious.test(req.path)) {
    return res.status(403).json({ error: "Forbidden" });
  }
  next();
});

/* ── CORS — restrict to known origins ── */
const ALLOWED_ORIGINS = (process.env.ALLOWED_ORIGINS || "")
  .split(",").map(s => s.trim()).filter(Boolean);
/* Always allow localhost dev + the production domain */
const DEFAULT_ORIGINS = [
  "http://localhost:5173",
  "http://localhost:3000",
  "http://localhost:4173",
  "https://timezen.vglgroup.com",
];
const corsOrigins = ALLOWED_ORIGINS.length > 0 ? ALLOWED_ORIGINS : DEFAULT_ORIGINS;

app.use(cors({
  origin: (origin, cb) => {
    /* Allow requests with no origin (mobile apps, curl, Postman) */
    if (!origin || corsOrigins.includes(origin)) return cb(null, true);
    cb(new Error(`CORS: origin ${origin} not allowed`));
  },
  credentials: true,
}));

app.use(compression());
app.use(express.json({ limit: "2mb" }));  // reduced from 5mb — no endpoint needs >2mb

/* ── Rate limiters ── */
/* Login: max 50 attempts per 15 min per IP — blocks brute force */
const loginLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  max: 50,
  standardHeaders: true,
  legacyHeaders: false,
  message: { error: "Too many login attempts. Please wait 15 minutes and try again." },
});

/* Password changes: max 5 per 15 min per IP */
const pwChangeLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  max: 5,
  standardHeaders: true,
  legacyHeaders: false,
  message: { error: "Too many password change attempts. Please wait and try again." },
});

/* Sensitive admin operations: max 10 per 15 min per IP */
const adminLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  max: 10,
  standardHeaders: true,
  legacyHeaders: false,
  message: { error: "Too many requests. Please slow down." },
});

/* General API: max 200 req/min per IP — prevents flooding */
const apiLimiter = rateLimit({
  windowMs: 60 * 1000,
  max: 200,
  standardHeaders: true,
  legacyHeaders: false,
  message: { error: "Too many requests. Please slow down." },
});

app.use("/api/auth/login",           loginLimiter);
app.use("/api/auth/seed-admin",      adminLimiter);
app.use("/api/users/change-password", pwChangeLimiter);
app.use("/api/users/update-password", pwChangeLimiter);
app.use("/api/users/add",            adminLimiter);
app.use("/api/users/delete",         adminLimiter);
app.use("/api/timelog/clear",        adminLimiter);
app.use("/api/",                     apiLimiter);

/* ══════════════════════════════════════════════════════════════
   GLOBAL AUTH GUARD
   Every /api route requires a valid login token EXCEPT the two
   public bootstrap/login endpoints below. This is the core fix for
   the "Improper Access Control" finding — no endpoint can be reached
   anonymously anymore.
   ══════════════════════════════════════════════════════════════ */
const PUBLIC_API_PATHS = new Set([
  "/api/auth/login",
  "/api/auth/seed-admin",   // one-time bootstrap; self-guards (fails if an admin exists)
]);
app.use((req, res, next) => {
  if (!req.path.startsWith("/api/")) return next();   // static assets, etc.
  if (PUBLIC_API_PATHS.has(req.path)) return next();
  return authMiddleware(req, res, next);
});

/* ══════════════════════════════════════════════════════════════
   DATABASE CONFIG — fill in your SQL Server details below
   ══════════════════════════════════════════════════════════════ */
const DB_CONFIG = {
  user:     process.env.DB_USER     || "PyAiapp",
  password: process.env.DB_PASSWORD || "Aiuser123",
  server:   process.env.SERVER_IP   || "192.168.7.14",
  database: process.env.DB_NAME     || "AIDB",
  port:     parseInt(process.env.DB_PORT) || 1433,
  connectionTimeout: 20000,   // 20s to establish initial connection
  requestTimeout:    30000,   // 30s per SQL query before timing out
  options: {
    encrypt:               process.env.DB_ENCRYPT === "true" || false,
    trustServerCertificate: true,
    enableArithAbort:       true,
  },
  pool: {
    max: 50,                       // enough for 200-300 concurrent users
    min: 2,                        // keep 2 warm connections ready
    idleTimeoutMillis: 30000,
    acquireTimeoutMillis: 20000,   // wait up to 20s for a free pool slot
    createTimeoutMillis: 20000,    // wait up to 20s when creating a new connection
    destroyTimeoutMillis: 5000,
    reapIntervalMillis:  1000,     // check for idle connections every 1s
    createRetryIntervalMillis: 200,
  },
};

console.log("[WorkPulse] DB Server:", DB_CONFIG.server, "| DB:", DB_CONFIG.database);
/* ══════════════════════════════════════════════════════════════ */

/* ── Connection pool (singleton with auto-reconnect) ── */
let pool;
async function getPool() {
  if (pool && pool.connected) return pool;
  if (pool && pool.connecting) {
    // wait for existing connect attempt
    await new Promise(r => setTimeout(r, 500));
    return getPool();
  }
  try {
    pool = await sql.connect(DB_CONFIG);
    pool.on("error", err => {
      console.error("[WorkPulse] DB pool error — will reconnect on next request:", err.message);
      pool = null;
    });
    console.log("[WorkPulse] DB connected ✓");
  } catch (err) {
    pool = null;
    console.error("[WorkPulse] DB connection failed:", err.message);
    throw err;
  }
  return pool;
}

/* ══════════════════════════════════════════════════════════════
   AUTO-CREATE TABLES  (mirrors WorkPulse_Tables.sql)
   NOTE: No rows are seeded automatically. Only admins/leads can
   create users via the portal UI (/api/users/add endpoint).
   On a fresh DB the first admin must be inserted manually once
   (or via a one-time seed script) before the app can be used.
   ══════════════════════════════════════════════════════════════ */
async function initDB() {
  const p = await getPool();

  /* ── WorkPulse_Users ── */
  await p.request().query(`
    IF NOT EXISTS (
      SELECT 1 FROM INFORMATION_SCHEMA.TABLES
      WHERE TABLE_NAME = 'WorkPulse_Users'
    )
    CREATE TABLE WorkPulse_Users (
      ID           VARCHAR(20)   NOT NULL PRIMARY KEY,
      Full_Name    VARCHAR(100)  NOT NULL,
      Email        VARCHAR(150)  NOT NULL UNIQUE,
      Password     VARCHAR(255)  NOT NULL,   -- stores bcrypt hash ($2b$...)
      Role         VARCHAR(50)   NULL,
      Team         VARCHAR(50)   NULL,
      Position     VARCHAR(100)  NULL,
      Status       VARCHAR(20)   NOT NULL DEFAULT 'active',
      Created_By   VARCHAR(20)   NULL,
      Created_At   DATETIME2     NULL     DEFAULT GETUTCDATE(),
      Lead_ID      VARCHAR(20)   NULL,
      Emp_ID       VARCHAR(20)   NULL,
      Avatar       VARCHAR(10)   NULL
    )
  `);

  /* ── WorkPulse_TimeLog ── */
  await p.request().query(`
    IF NOT EXISTS (
      SELECT 1 FROM INFORMATION_SCHEMA.TABLES
      WHERE TABLE_NAME = 'WorkPulse_TimeLog'
    )
    CREATE TABLE WorkPulse_TimeLog (
      ID             INT           NOT NULL IDENTITY(1,1) PRIMARY KEY,
      Name           VARCHAR(100)  NOT NULL,
      Email_ID       VARCHAR(150)  NOT NULL,
      Date           DATE          NOT NULL,
      Location       VARCHAR(100)  NULL,
      Minutes_Worked INT           NOT NULL DEFAULT 0 CHECK (Minutes_Worked >= 0),
      Project_Name   VARCHAR(150)  NULL,
      JIRA_No        VARCHAR(100)  NULL,
      Task_Type      VARCHAR(100)  NULL,
      Destination    VARCHAR(150)  NULL,
      Description    NVARCHAR(MAX) NULL,
      Submitted_At   DATETIME2     NOT NULL DEFAULT GETUTCDATE(),
      CONSTRAINT FK_TimeLog_User
        FOREIGN KEY (Email_ID) REFERENCES WorkPulse_Users(Email)
        ON UPDATE CASCADE ON DELETE NO ACTION
    )
  `);

  await p.request().query(`
    IF COL_LENGTH('WorkPulse_TimeLog', 'JIRA_No') IS NULL
      ALTER TABLE WorkPulse_TimeLog ADD JIRA_No VARCHAR(100) NULL
  `);

  console.log("[WorkPulse] ✅ Tables verified: WorkPulse_Users, WorkPulse_TimeLog");

  /* ── Performance indexes ─────────────────────────────────────────────────
     Created once on first run (IF NOT EXISTS). Critical for query speed
     when WorkPulse_TimeLog grows to 50,000+ rows with 200-300 daily users. */
  const indexes = [
    /* TimeLog — most queried columns */
    [`IX_TimeLog_Email_Date`,
     `CREATE INDEX IX_TimeLog_Email_Date ON WorkPulse_TimeLog (Email_ID, Date DESC)`],
    [`IX_TimeLog_Date`,
     `CREATE INDEX IX_TimeLog_Date       ON WorkPulse_TimeLog (Date DESC)`],
    [`IX_TimeLog_Submitted`,
     `CREATE INDEX IX_TimeLog_Submitted  ON WorkPulse_TimeLog (Submitted_At DESC)`],
    /* Users — role + lead filtering */
    [`IX_Users_Role`,
     `CREATE INDEX IX_Users_Role    ON WorkPulse_Users (Role)`],
    [`IX_Users_Lead_ID`,
     `CREATE INDEX IX_Users_Lead_ID ON WorkPulse_Users (Lead_ID)`],
    [`IX_Users_Status`,
     `CREATE INDEX IX_Users_Status  ON WorkPulse_Users (Status)`],
  ];
  for (const [name, ddl] of indexes) {
    await p.request().query(`
      IF NOT EXISTS (
        SELECT 1 FROM sys.indexes
        WHERE name = '${name}'
          AND object_id = OBJECT_ID(
            '${name.startsWith("IX_TimeLog") ? "WorkPulse_TimeLog" : "WorkPulse_Users"}'
          )
      ) ${ddl}
    `);
  }
  console.log("[WorkPulse] ✅ Indexes verified");
}

/* ── Helper: format a JS Date (returned by mssql) to YYYY-MM-DD ── */
function fmtDate(d) {
  if (!d) return "";
  const dt = d instanceof Date ? d : new Date(d);
  return dt.toISOString().slice(0, 10);
}

/* ── Helper: format a JS Date to ISO string ── */
function fmtISO(d) {
  if (!d) return "";
  const dt = d instanceof Date ? d : new Date(d);
  return dt.toISOString();
}

/* ══════════════════════════════════════════════════════════════
   TIMELOG ENDPOINTS
   ══════════════════════════════════════════════════════════════ */

/* GET /api/timelog  →  all rows as JSON
   NOTE: CONVERT(VARCHAR(10), Date, 120) returns the DATE column as a plain
   "YYYY-MM-DD" string instead of a JS Date object.  Without this, the mssql
   driver returns a Date set to local-server midnight which JSON.stringify
   serialises as a UTC ISO string — shifting the date by -1 day in UTC+
   timezones (e.g. IST) and breaking every r.date === DEMO_TODAY comparison
   in the frontend.                                                           */
app.get("/api/timelog", async (req, res) => {
  try {
    const p      = await getPool();
    /* Optional pagination — ?limit=N&offset=M (default: last 2000 rows)
       Frontend can pass ?limit=all to get everything (for export/admin views).
       For day-to-day dashboard use, 2000 rows is more than enough.           */
    const limitAll = req.query.limit === "all";
    const limit    = limitAll ? 100000 : (parseInt(req.query.limit) || 2000);
    const offset   = parseInt(req.query.offset) || 0;

    /* ── Row-level scoping by role ──
       admin    → all rows
       lead     → own rows + their team members' rows
       employee → own rows only                              */
    const reqDb = p.request();
    let where = "";
    if (req.auth.role !== "admin") {
      const emails = req.auth.role === "lead"
        ? await leadScopeEmails(p, req.auth)
        : [(req.auth.email || "").toLowerCase()];
      emails.forEach((e, i) => reqDb.input(`e${i}`, sql.VarChar(150), e));
      where = `WHERE LOWER(Email_ID) IN (${emails.map((_, i) => `@e${i}`).join(",")})`;
    }

    const query = limitAll
      ? `SELECT ID, Name, Email_ID,
               CONVERT(VARCHAR(10), Date, 120) AS Date,
               Location, Minutes_Worked, Project_Name, JIRA_No,
               Task_Type, Destination, Description, Submitted_At
         FROM WorkPulse_TimeLog
         ${where}
         ORDER BY ID DESC`
      : `SELECT ID, Name, Email_ID,
               CONVERT(VARCHAR(10), Date, 120) AS Date,
               Location, Minutes_Worked, Project_Name, JIRA_No,
               Task_Type, Destination, Description, Submitted_At
         FROM WorkPulse_TimeLog
         ${where}
         ORDER BY ID DESC
         OFFSET ${offset} ROWS FETCH NEXT ${limit} ROWS ONLY`;

    const result = await reqDb.query(query);
    res.json({ rows: result.recordset });
  } catch (e) {
    console.error("[WorkPulse] GET /timelog:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* GET /api/timelog/count  →  row count */
app.get("/api/timelog/count", async (req, res) => {
  try {
    const p      = await getPool();
    const result = await p.request().query(
      `SELECT COUNT(*) AS cnt FROM WorkPulse_TimeLog`
    );
    res.json({ count: result.recordset[0].cnt });
  } catch (e) {
    res.json({ count: 0 });
  }
});

/* POST /api/timelog/add
   Inserts one report. Submitted_At is auto-stamped by the DB.
   Returns the new integer ID so the client can use it for
   subsequent update / delete calls.                              */
app.post("/api/timelog/add", async (req, res) => {
  const { date, location, minutes, project, jiraNo, task, destination, description } = req.body;

  if (!date) return res.status(400).json({ error: "date is required" });

  /* Identity is taken from the verified token, NOT the request body —
     a user can only log time for themselves. */
  const email = (req.auth.email || "").toLowerCase();
  const name  = req.auth.name || req.body.name || "";

  try {
    const p      = await getPool();
    const result = await p.request()
      .input("Name",          sql.VarChar(100),      name        || "")
      .input("Email_ID",      sql.VarChar(150),      email       || "")
      .input("Date",          sql.Date,              date        || "")
      .input("Location",      sql.VarChar(100),      location    || "")
      .input("Minutes_Worked",sql.Int,               parseInt(minutes) || 0)
      .input("Project_Name",  sql.VarChar(150),      project     || "")
      .input("JIRA_No",       sql.VarChar(100),      jiraNo      || "")
      .input("Task_Type",     sql.VarChar(100),      task        || "")
      .input("Destination",   sql.VarChar(150),      destination || "")
      .input("Description",   sql.NVarChar(sql.MAX), description || "")
      .query(`
        INSERT INTO WorkPulse_TimeLog
          (Name, Email_ID, Date, Location, Minutes_Worked,
           Project_Name, JIRA_No, Task_Type, Destination, Description)
        OUTPUT INSERTED.ID
        VALUES
          (@Name, @Email_ID, @Date, @Location, @Minutes_Worked,
           @Project_Name, @JIRA_No, @Task_Type, @Destination, @Description)
      `);

    const newId  = result.recordset[0].ID;
    const cnt    = await p.request().query(`SELECT COUNT(*) AS cnt FROM WorkPulse_TimeLog`);
    const count  = cnt.recordset[0].cnt;
    console.log(`[WorkPulse] ✅ Inserted timelog row ID=${newId} — total: ${count}`);
    res.json({ ok: true, dbId: newId, count });
  } catch (e) {
    console.error("[WorkPulse] POST /timelog/add:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* POST /api/timelog/update  →  update by integer primary key ID */
app.post("/api/timelog/update", async (req, res) => {
  const { id, location, minutes, project, jiraNo, task, destination, description, date } = req.body;

  if (!id) return res.status(400).json({ error: "id (integer PK) is required" });

  try {
    const p = await getPool();

    /* ── Ownership check ── only the row's owner, an admin, or the
       owner's lead may edit it. Closes the IDOR on this endpoint. */
    const owner = await assertCanModifyTimelog(p, req.auth, id);
    if (owner.error) return res.status(owner.status).json({ error: owner.error });

    const result = await p.request()
      .input("ID",            sql.Int,               parseInt(id))
      .input("Location",      sql.VarChar(100),      location    || "")
      .input("Minutes_Worked",sql.Int,               parseInt(minutes) || 0)
      .input("Project_Name",  sql.VarChar(150),      project     || "")
      .input("JIRA_No",       sql.VarChar(100),      jiraNo      || "")
      .input("Task_Type",     sql.VarChar(100),      task        || "")
      .input("Destination",   sql.VarChar(150),      destination || "")
      .input("Description",   sql.NVarChar(sql.MAX), description || "")
      .input("Date",          sql.Date,              date        || "")
      .query(`
        UPDATE WorkPulse_TimeLog SET
          Location       = @Location,
          Minutes_Worked = @Minutes_Worked,
          Project_Name   = @Project_Name,
          JIRA_No        = @JIRA_No,
          Task_Type      = @Task_Type,
          Destination    = @Destination,
          Description    = @Description,
          Date           = @Date
        WHERE ID = @ID
      `);

    console.log(`[WorkPulse] ✏️  Updated timelog ID=${id} — rows affected: ${result.rowsAffected[0]}`);
    res.json({ ok: true, updated: result.rowsAffected[0] });
  } catch (e) {
    console.error("[WorkPulse] POST /timelog/update:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* POST /api/timelog/delete  →  delete by integer primary key ID */
app.post("/api/timelog/delete", async (req, res) => {
  const { id } = req.body;

  if (!id) return res.status(400).json({ error: "id (integer PK) is required" });

  try {
    const p = await getPool();

    /* Same ownership rule as update — no deleting other people's rows by ID. */
    const owner = await assertCanModifyTimelog(p, req.auth, id);
    if (owner.error) return res.status(owner.status).json({ error: owner.error });

    const result = await p.request()
      .input("ID", sql.Int, parseInt(id))
      .query(`DELETE FROM WorkPulse_TimeLog WHERE ID = @ID`);

    console.log(`[WorkPulse] 🗑  Deleted timelog ID=${id} (${result.rowsAffected[0]} row)`);
    res.json({ ok: true });
  } catch (e) {
    console.error("[WorkPulse] POST /timelog/delete:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* POST /api/timelog/clear  →  delete ALL rows (admin only) */
app.post("/api/timelog/clear", async (req, res) => {
  /* Admin-only — derived from the verified token, not a forgeable body field. */
  if (req.auth.role !== "admin") {
    return res.status(403).json({ error: "Only admins can clear the time log" });
  }
  try {
    const p = await getPool();
    await p.request().query(`DELETE FROM WorkPulse_TimeLog`);
    console.log("[WorkPulse] 🧹 Cleared WorkPulse_TimeLog");
    res.json({ ok: true });
  } catch (e) {
    console.error("[WorkPulse] POST /timelog/clear:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* GET /api/timelog/export-csv  →  stream CSV download */
app.get("/api/timelog/export-csv", async (req, res) => {
  try {
    const p = await getPool();

    /* Same role-based row scoping as GET /timelog — a CSV export must not
       leak rows the caller isn't allowed to see. */
    const reqDb = p.request();
    let where = "";
    if (req.auth.role !== "admin") {
      const emails = req.auth.role === "lead"
        ? await leadScopeEmails(p, req.auth)
        : [(req.auth.email || "").toLowerCase()];
      emails.forEach((e, i) => reqDb.input(`e${i}`, sql.VarChar(150), e));
      where = `WHERE LOWER(Email_ID) IN (${emails.map((_, i) => `@e${i}`).join(",")})`;
    }

    const result = await reqDb.query(`
      SELECT Name, Email_ID, Date, Location, Minutes_Worked,
             Project_Name, JIRA_No, Task_Type, Destination, Description, Submitted_At
      FROM WorkPulse_TimeLog ${where} ORDER BY ID ASC
    `);

    const esc = v => {
      const s = String(v ?? "").replace(/"/g, '""').replace(/\r\n|\r|\n/g, " ");
      return `"${s}"`;
    };

    const header = "Name,Email_ID,Date,Location,Minutes_Worked,Project_Name,JIRA_No,Task_Type,Destination,Description,Submitted_At\r\n";
    const rows   = result.recordset.map(r =>
      [esc(r.Name), esc(r.Email_ID), esc(fmtDate(r.Date)), esc(r.Location),
       esc(r.Minutes_Worked), esc(r.Project_Name), esc(r.JIRA_No), esc(r.Task_Type),
       esc(r.Destination), esc(r.Description), esc(fmtISO(r.Submitted_At))].join(",")
    ).join("\r\n");

    const csv      = header + rows + (rows ? "\r\n" : "");
    const filename = `WorkPulse_TimeLog_${new Date().toISOString().slice(0, 10)}.csv`;
    res.setHeader("Content-Type", "text/csv; charset=utf-8");
    res.setHeader("Content-Disposition", `attachment; filename="${filename}"`);
    res.send(csv);
  } catch (e) {
    console.error("[WorkPulse] GET /timelog/export-csv:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* ══════════════════════════════════════════════════════════════
   USERS ENDPOINTS
   ══════════════════════════════════════════════════════════════ */

/* GET /api/users  →  all users as JSON — Password column intentionally excluded */
app.get("/api/users", async (req, res) => {
  try {
    const p      = await getPool();
    const result = await p.request().query(`
      SELECT ID, Full_Name, Email, Role, Team, Position,
             Status, Created_By, Created_At, Lead_ID, Emp_ID, Avatar
      FROM WorkPulse_Users
    `);
    res.json({ users: result.recordset });
  } catch (e) {
    console.error("[WorkPulse] GET /users:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* POST /api/users/sync
   Full sync: MERGE (upsert) all provided users then delete any
   rows in WorkPulse_Users whose ID is no longer in the list.
   PASSWORD is intentionally NEVER updated here — use /api/users/add
   for new users (password hashed there) and /api/users/update-password
   to change an existing user's password.                        */
app.post("/api/users/sync", requireRole("admin"), async (req, res) => {
  const { users } = req.body;
  if (!Array.isArray(users) || users.length === 0) {
    return res.status(400).json({ error: "users array (non-empty) required" });
  }

  try {
    const p = await getPool();

    /* ── IMPORTANT: No DELETE here. ──────────────────────────────────────────
       The original DELETE WHERE ID NOT IN (...) was silently wiping users
       whenever the frontend's users state was a partial list (e.g. after a
       filtered view called setUsers with fewer rows).  Deletion must only
       happen through an explicit intentional call — never as a side-effect
       of a background sync.  Use DELETE /api/users/delete for explicit removal.
       ──────────────────────────────────────────────────────────────────────── */

    /* Wrap all MERGEs in a single transaction — all succeed or all roll back.
       This prevents partial sync where users 1-14 are updated but 15-30 fail. */
    const transaction = new sql.Transaction(p);
    await transaction.begin();
    try {
      for (const u of users) {
        await new sql.Request(transaction)
          .input("ID",         sql.VarChar(20),  u.id        || "")
          .input("Full_Name",  sql.VarChar(100), u.name      || "")
          .input("Email",      sql.VarChar(150), u.email     || "")
          .input("Role",       sql.VarChar(50),  u.role      || "employee")
          .input("Team",       sql.VarChar(50),  u.team      || "")
          .input("Position",   sql.VarChar(100), u.pos       || "")
          .input("Status",     sql.VarChar(20),  u.status    || "active")
          .input("Created_By", sql.VarChar(20),  u.createdBy || "system")
          .input("Lead_ID",    sql.VarChar(20),  u.leadId    || "")
          .input("Emp_ID",     sql.VarChar(20),  u.empId     || "")
          .input("Avatar",     sql.VarChar(10),  u.avatar    || "")
          .query(`
            MERGE WorkPulse_Users AS target
            USING (VALUES (@ID, @Full_Name, @Email, @Role, @Team,
                           @Position, @Status, @Created_By, @Lead_ID, @Emp_ID, @Avatar))
              AS source (ID, Full_Name, Email, Role, Team,
                         Position, Status, Created_By, Lead_ID, Emp_ID, Avatar)
            ON target.ID = source.ID
            WHEN MATCHED THEN UPDATE SET
              Full_Name  = source.Full_Name,
              Email      = source.Email,
              Role       = source.Role,
              Team       = source.Team,
              Position   = source.Position,
              Status     = source.Status,
              Created_By = source.Created_By,
              Lead_ID    = source.Lead_ID,
              Emp_ID     = source.Emp_ID,
              Avatar     = source.Avatar
            WHEN NOT MATCHED THEN
              INSERT (ID, Full_Name, Email, Password, Role, Team,
                      Position, Status, Created_By, Lead_ID, Emp_ID, Avatar)
              VALUES (source.ID, source.Full_Name, source.Email,
                      '!!ACCOUNT_LOCKED_SET_PASSWORD!!',
                      source.Role, source.Team, source.Position, source.Status,
                      source.Created_By, source.Lead_ID, source.Emp_ID, source.Avatar);
          `);
      }
      await transaction.commit();
    } catch (mergeErr) {
      await transaction.rollback();
      throw mergeErr;
    }

    console.log(`[WorkPulse] 🔄 Upserted ${users.length} user(s) in WorkPulse_Users (no deletions — use /api/users/delete for explicit removal)`);
    res.json({ ok: true, synced: users.length });
  } catch (e) {
    console.error("[WorkPulse] POST /users/sync:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* POST /api/users/add
   Create a single new user (admin or lead only, enforced on client).
   Password is hashed with bcrypt before storing.                 */
app.post("/api/users/add", async (req, res) => {
  const { id, name, email, password, role, team, pos, status, createdBy, leadId, empId, avatar } = req.body;

  if (!id || !email || !password) {
    return res.status(400).json({ error: "id, email and password are required" });
  }
  if (!["admin", "lead", "employee"].includes(role)) {
    return res.status(400).json({ error: "role must be admin, lead, or employee" });
  }

  /* Authorization: admins may create anyone. Leads may only add
     employees, and only onto their own team. Everyone else: denied. */
  if (req.auth.role === "lead") {
    if (role !== "employee") {
      return res.status(403).json({ error: "Leads can only add employees." });
    }
    if ((leadId || "") !== req.auth.id) {
      return res.status(403).json({ error: "Leads can only add members to their own team." });
    }
  } else if (req.auth.role !== "admin") {
    return res.status(403).json({ error: "You don't have permission to create accounts." });
  }

  const pwErr = validatePassword(password);
  if (pwErr) return res.status(400).json({ error: pwErr });

  try {
    const p        = await getPool();
    const hashedPw = await bcrypt.hash(password, SALT_ROUNDS);

    await p.request()
      .input("ID",         sql.VarChar(20),       id          || "")
      .input("Full_Name",  sql.VarChar(100),      name        || "")
      .input("Email",      sql.VarChar(150),      email       || "")
      .input("Password",   sql.VarChar(255),      hashedPw)
      .input("Role",       sql.VarChar(50),       role        || "employee")
      .input("Team",       sql.VarChar(50),       team        || "")
      .input("Position",   sql.VarChar(100),      pos         || "")
      .input("Status",     sql.VarChar(20),       status      || "active")
      .input("Created_By", sql.VarChar(20),       createdBy   || "system")
      .input("Lead_ID",    sql.VarChar(20),       leadId      || "")
      .input("Emp_ID",     sql.VarChar(20),       empId       || "")
      .input("Avatar",     sql.VarChar(10),       avatar      || "")
      .query(`
        INSERT INTO WorkPulse_Users
          (ID, Full_Name, Email, Password, Role, Team, Position, Status,
           Created_By, Lead_ID, Emp_ID, Avatar)
        VALUES
          (@ID, @Full_Name, @Email, @Password, @Role, @Team, @Position,
           @Status, @Created_By, @Lead_ID, @Emp_ID, @Avatar)
      `);

    console.log(`[WorkPulse] ✅ Created user ${id} (${role}) — ${email}`);
    res.json({ ok: true });
  } catch (e) {
    /* Duplicate email / PK will produce a SQL unique-constraint error */
    if (e.message && e.message.includes("UNIQUE KEY") || e.number === 2627 || e.number === 2601) {
      return res.status(409).json({ error: "Email or ID already exists" });
    }
    console.error("[WorkPulse] POST /users/add:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* POST /api/users/delete
   Hard-deletes one user account.
   Because WorkPulse_TimeLog.Email_ID has ON DELETE NO ACTION, we must
   remove the user's timelog rows first before deleting the user row.
   Also blocks deletion of the last remaining admin account.            */
app.post("/api/users/delete", async (req, res) => {
  const { id } = req.body;
  if (!id) return res.status(400).json({ error: "id is required" });

  try {
    const p = await getPool();

    /* Fetch the user to get their email, role and lead */
    const found = await p.request()
      .input("ID", sql.VarChar(20), id)
      .query(`SELECT ID, Email, Role, Lead_ID FROM WorkPulse_Users WHERE ID = @ID`);

    const row = found.recordset[0];
    if (!row) return res.status(404).json({ error: "User not found" });

    /* Authorization: admins may delete anyone; leads may delete only
       employees on their own team; employees may delete no one. */
    if (req.auth.role === "lead") {
      if (row.Role !== "employee" || (row.Lead_ID || "") !== req.auth.id) {
        return res.status(403).json({ error: "Leads can only remove members of their own team." });
      }
    } else if (req.auth.role !== "admin") {
      return res.status(403).json({ error: "You don't have permission to delete accounts." });
    }

    /* Protect the last admin — must always be at least one */
    if (row.Role === "admin") {
      const adminCount = await p.request()
        .query(`SELECT COUNT(*) AS cnt FROM WorkPulse_Users WHERE Role = 'admin'`);
      if (adminCount.recordset[0].cnt <= 1) {
        return res.status(400).json({ error: "Cannot delete the last admin account" });
      }
    }

    /* Step 1 — remove timelog rows (FK: ON DELETE NO ACTION) */
    const tl = await p.request()
      .input("Email", sql.VarChar(150), row.Email)
      .query(`DELETE FROM WorkPulse_TimeLog WHERE Email_ID = @Email`);
    const tlDeleted = tl.rowsAffected[0];

    /* Step 2 — delete the user */
    await p.request()
      .input("ID", sql.VarChar(20), id)
      .query(`DELETE FROM WorkPulse_Users WHERE ID = @ID`);

    console.log(`[WorkPulse] 🗑 Deleted user ID=${id} (${row.Email}) + ${tlDeleted} timelog row(s)`);
    res.json({ ok: true, timelogDeleted: tlDeleted });
  } catch (e) {
    console.error("[WorkPulse] POST /users/delete:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* POST /api/users/update-profile
   Explicitly updates Full_Name, Email, Position and Avatar for one user.
   Uses a plain UPDATE (not MERGE) so that SQL Server's ON UPDATE CASCADE
   on WorkPulse_TimeLog.Email_ID fires correctly — MERGE + FK CASCADE can
   silently fail or deadlock in some SQL Server configurations.
   Returns 409 if the new email is already taken by another account.       */
app.post("/api/users/update-profile", async (req, res) => {
  const { id, name, email, pos, avatar } = req.body;
  if (!id || !email) return res.status(400).json({ error: "id and email are required" });

  const cleanEmail = (email || "").trim().toLowerCase();

  try {
    const p = await getPool();

    /* Authorization: a user may edit their own profile; admins may edit
       anyone; leads may edit members of their own team. */
    if (req.auth.id !== id && req.auth.role !== "admin") {
      let allowed = false;
      if (req.auth.role === "lead") {
        const tgt = await p.request()
          .input("ID", sql.VarChar(20), id)
          .query(`SELECT Lead_ID FROM WorkPulse_Users WHERE ID = @ID`);
        allowed = tgt.recordset[0] && (tgt.recordset[0].Lead_ID || "") === req.auth.id;
      }
      if (!allowed) return res.status(403).json({ error: "You don't have permission to edit this profile." });
    }

    /* Check the new email isn't already taken by a different user */
    const conflict = await p.request()
      .input("Email", sql.VarChar(150), cleanEmail)
      .input("ID",    sql.VarChar(20),  id)
      .query(`SELECT COUNT(*) AS cnt FROM WorkPulse_Users WHERE LOWER(Email) = @Email AND ID <> @ID`);
    if (conflict.recordset[0].cnt > 0) {
      return res.status(409).json({ error: "Email is already taken by another account" });
    }

    await p.request()
      .input("ID",        sql.VarChar(20),  id)
      .input("Full_Name", sql.VarChar(100), (name  || "").trim())
      .input("Email",     sql.VarChar(150), cleanEmail)
      .input("Position",  sql.VarChar(100), (pos   || "").trim())
      .input("Avatar",    sql.VarChar(10),  (avatar|| "").trim())
      .query(`
        UPDATE WorkPulse_Users
        SET Full_Name = @Full_Name,
            Email     = @Email,
            Position  = @Position,
            Avatar    = @Avatar
        WHERE ID = @ID
      `);

    console.log(`[WorkPulse] ✅ Profile updated for user ID=${id} — new email: ${cleanEmail}`);
    res.json({ ok: true });
  } catch (e) {
    console.error("[WorkPulse] POST /users/update-profile:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* ── Password policy helper ─────────────────────────────────────────────────
   Passwords must be alphanumeric only (a-z, A-Z, 0-9) — no special characters.
   Applied on every endpoint that sets or changes a password.                   */
const PW_REGEX = /^[a-zA-Z0-9]+$/;
const PW_MIN   = 6;
function validatePassword(pw) {
  if (!pw || pw.length < PW_MIN)    return `Password must be at least ${PW_MIN} characters`;
  if (!PW_REGEX.test(pw))           return "Password must contain only letters and numbers (no special characters)";
  return null; // valid
}

/* POST /api/users/update-password
   Update a single user's password (hashed).                     */
app.post("/api/users/update-password", async (req, res) => {
  const { id, newPassword } = req.body;
  if (!id || !newPassword) return res.status(400).json({ error: "id and newPassword required" });

  const pwErr = validatePassword(newPassword);
  if (pwErr) return res.status(400).json({ error: pwErr });

  try {
    const p = await getPool();

    /* Authorization: self, admin, or the user's lead. Without this, anyone
       could reset any account's password by ID (no current-password check). */
    if (req.auth.id !== id && req.auth.role !== "admin") {
      let allowed = false;
      if (req.auth.role === "lead") {
        const tgt = await p.request()
          .input("ID", sql.VarChar(20), id)
          .query(`SELECT Lead_ID FROM WorkPulse_Users WHERE ID = @ID`);
        allowed = tgt.recordset[0] && (tgt.recordset[0].Lead_ID || "") === req.auth.id;
      }
      if (!allowed) return res.status(403).json({ error: "You don't have permission to reset this password." });
    }

    const hashedPw = await bcrypt.hash(newPassword, SALT_ROUNDS);
    await p.request()
      .input("ID",       sql.VarChar(20),  id)
      .input("Password", sql.VarChar(255), hashedPw)
      .query(`UPDATE WorkPulse_Users SET Password = @Password WHERE ID = @ID`);

    res.json({ ok: true });
  } catch (e) {
    console.error("[WorkPulse] POST /users/update-password:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* POST /api/users/change-password
   Verifies the current password against the stored bcrypt hash,
   then replaces it with the new hashed password.
   Returns 401 if currentPassword doesn't match.                 */
app.post("/api/users/change-password", async (req, res) => {
  const { id, currentPassword, newPassword } = req.body;
  if (!id || !currentPassword || !newPassword) {
    return res.status(400).json({ error: "id, currentPassword, and newPassword are required" });
  }

  /* A user may only change their own password (admins may change anyone's). */
  if (req.auth.id !== id && req.auth.role !== "admin") {
    return res.status(403).json({ error: "You can only change your own password." });
  }

  const pwErr = validatePassword(newPassword);
  if (pwErr) return res.status(400).json({ error: pwErr });

  try {
    const p      = await getPool();
    const result = await p.request()
      .input("ID", sql.VarChar(20), id)
      .query(`SELECT Password FROM WorkPulse_Users WHERE ID = @ID`);

    const row = result.recordset[0];
    if (!row) return res.status(404).json({ error: "User not found" });

    const match = await bcrypt.compare(currentPassword, row.Password);
    if (!match) return res.status(401).json({ error: "Current password is incorrect" });

    const hashedPw = await bcrypt.hash(newPassword, SALT_ROUNDS);
    await p.request()
      .input("ID",       sql.VarChar(20),  id)
      .input("Password", sql.VarChar(255), hashedPw)
      .query(`UPDATE WorkPulse_Users SET Password = @Password WHERE ID = @ID`);

    console.log(`[WorkPulse] 🔐 Password changed for user ID=${id}`);
    res.json({ ok: true });
  } catch (e) {
    console.error("[WorkPulse] POST /users/change-password:", e.message);
    res.status(500).json({ error: e.message });
  }
});


/* POST /api/auth/seed-admin
   One-time endpoint to create the first admin account.
   Fails silently if an admin already exists — safe to call repeatedly.
   DELETE this endpoint once your first admin is created if desired.  */
app.post("/api/auth/seed-admin", async (req, res) => {
  const { id, name, email, password, team, pos, avatar } = req.body;
  if (!email || !password) return res.status(400).json({ error: "email and password required" });

  try {
    const p = await getPool();

    /* Check if any admin already exists */
    const existing = await p.request().query(
      `SELECT COUNT(*) AS cnt FROM WorkPulse_Users WHERE Role = 'admin'`
    );
    if (existing.recordset[0].cnt > 0) {
      return res.status(409).json({ error: "An admin account already exists. Use /api/users/add instead." });
    }

    const hashedPw = await bcrypt.hash(password, SALT_ROUNDS);
    await p.request()
      .input("ID",       sql.VarChar(20),  id        || "admin1")
      .input("Name",     sql.VarChar(100), name      || "Super Admin")
      .input("Email",    sql.VarChar(150), email.trim().toLowerCase())
      .input("Password", sql.VarChar(255), hashedPw)
      .input("Team",     sql.VarChar(50),  team      || "All Teams")
      .input("Pos",      sql.VarChar(100), pos       || "Super Admin")
      .input("Avatar",   sql.VarChar(10),  avatar    || "SA")
      .query(`
        INSERT INTO WorkPulse_Users
          (ID, Full_Name, Email, Password, Role, Team, Position, Status, Created_By, Lead_ID, Emp_ID, Avatar)
        VALUES
          (@ID, @Name, @Email, @Password, 'admin', @Team, @Pos, 'active', 'system', '', '', @Avatar)
      `);

    console.log(`[WorkPulse] ✅ First admin created: ${email}`);
    res.json({ ok: true, message: `Admin account created for ${email}` });
  } catch (e) {
    console.error("[WorkPulse] POST /auth/seed-admin:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* ── Cloudflare Turnstile verification ── */
async function verifyTurnstile(token, remoteip) {
  if (!token) return false;
  const body = new URLSearchParams({
    secret:   process.env.TURNSTILE_SECRET_KEY,
    response: token,
    remoteip: remoteip || "",
  });
  try {
    const res  = await fetch("https://challenges.cloudflare.com/turnstile/v0/siteverify", {
      method:  "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body:    body.toString(),
    });
    const data = await res.json();
    return data.success === true;
  } catch (e) {
    console.error("[WorkPulse] Turnstile verify error:", e.message);
    return false;
  }
}

/* POST /api/auth/login
   Validates email + plain-text password against the bcrypt hash
   stored in the DB.  Returns the user record (without password)
   on success, or 401 on failure.                                */
app.post("/api/auth/login", async (req, res) => {
  const { email, password, turnstileToken } = req.body;
  if (!email || !password) return res.status(400).json({ error: "email and password required" });

  /* Verify Cloudflare Turnstile token before doing anything else */
  let turnstileOk = false;
  try {
    const ip = req.headers["cf-connecting-ip"] || req.headers["x-forwarded-for"] || req.socket.remoteAddress;
    turnstileOk = await verifyTurnstile(turnstileToken, ip);
  } catch (turnstileErr) {
    console.error("[WorkPulse] Turnstile verification threw:", turnstileErr.message);
    return res.status(503).json({ error: "Security check service unavailable. Please try again later." });
  }
  if (!turnstileOk) {
    return res.status(403).json({ error: "Security check failed. Please try again." });
  }
  try {
    const p      = await getPool();
    const result = await p.request()
      .input("Email", sql.VarChar(150), email.trim().toLowerCase())
      .query(`SELECT * FROM WorkPulse_Users WHERE LOWER(Email) = @Email`);

    const row = result.recordset[0];
    const maskedEmail = email.replace(/^(.{3}).*(@.*)$/, "$1***$2");

    /* Always run a bcrypt comparison — against the real hash if the account
       exists, or a fixed decoy hash if it doesn't. This keeps response time
       identical whether or not the email is registered, so an attacker can't
       enumerate valid accounts by timing the response. */
    const match = await bcrypt.compare(password, row ? row.Password : DUMMY_PW_HASH);

    /* Identical generic response for "no such email" AND "wrong password" —
       neither reveals whether the account exists. */
    if (!row || !match) {
      console.log(`[WorkPulse] Login failed for: ${maskedEmail}`);
      return res.status(401).json({ error: "Invalid email or password" });
    }

    /* Credentials are valid. Only now is it safe to disclose an inactive
       account — doing so requires the correct password, so it's not an
       enumeration vector. */
    if (row.Status !== "active") {
      console.log(`[WorkPulse] Login blocked — account inactive: ${maskedEmail}`);
      return res.status(403).json({ error: "Your account is inactive. Contact your administrator." });
    }

    console.log(`[WorkPulse] Login success for: ${maskedEmail}`);

    /* Issue a signed session token — the client sends this on every
       subsequent request and the server verifies identity + role from it. */
    const token = signToken({
      id:     row.ID,
      email:  (row.Email || "").toLowerCase(),
      role:   row.Role,
      leadId: row.Lead_ID || "",
      name:   row.Full_Name || "",
    });

    /* Return the user record, never the password hash */
    res.json({
      ok:   true,
      token,
      user: {
        id:        row.ID,
        name:      row.Full_Name,
        email:     row.Email,
        role:      row.Role,
        team:      row.Team,
        pos:       row.Position,
        status:    row.Status,
        leadId:    row.Lead_ID    || "",
        empId:     row.Emp_ID     || undefined,
        avatar:    row.Avatar     || "",
        createdBy: row.Created_By || "system",
        createdAt: row.Created_At
          ? (row.Created_At instanceof Date ? row.Created_At : new Date(row.Created_At)).toISOString()
          : "",
      },
    });
  } catch (e) {
    console.error("[WorkPulse] POST /auth/login:", e.message);
    const isConnErr = /connect|ENOTFOUND|ECONNREFUSED|ESOCKET|socket|network/i.test(e.message);
    const isTimeout = /timeout|timed out/i.test(e.message);
    const safeMsg   = isConnErr ? "Unable to reach the database. Please try again later."
                    : isTimeout ? "The request timed out. Please try again."
                    :             "Login failed due to a server error. Please try again.";
    res.status(500).json({ error: safeMsg });
  }
});


/* GET /api/teams/names  →  { teams: [{ leadId, teamName }] }
   Returns the current team name for each lead, derived directly
   from WorkPulse_Users (no separate table needed).              */
app.get("/api/teams/names", async (req, res) => {
  try {
    const p      = await getPool();
    const result = await p.request().query(
      `SELECT ID AS leadId, Team AS teamName FROM WorkPulse_Users WHERE Role = 'lead'`
    );
    res.json({ teams: result.recordset });
  } catch (e) {
    console.error("[WorkPulse] GET /teams/names:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* POST /api/teams/seed
   Accepted for compatibility — actual team names are authoritative
   in WorkPulse_Users.Team so no separate storage is needed.      */
app.post("/api/teams/seed", async (req, res) => {
  res.json({ ok: true, seeded: 0 });
});

/* POST /api/teams/rename
   Renames a team across all users in WorkPulse_Users.
   Body: { oldName: "Engineering", newName: "Platform" }
   Returns: { ok: true, updated: <rowsAffected> }             */
app.post("/api/teams/rename", async (req, res) => {
  const { oldName, newName } = req.body;
  if (!oldName || !newName) {
    return res.status(400).json({ error: "oldName and newName are required" });
  }
  if (oldName.trim() === newName.trim()) {
    return res.status(400).json({ error: "New name must differ from old name" });
  }
  try {
    const p = await getPool();

    /* Authorization: admins may rename any team; a lead may rename only
       their own team (their current Team must match oldName). */
    if (req.auth.role === "lead") {
      const me = await p.request()
        .input("ID", sql.VarChar(20), req.auth.id)
        .query(`SELECT Team FROM WorkPulse_Users WHERE ID = @ID`);
      if (!me.recordset[0] || (me.recordset[0].Team || "").trim() !== oldName.trim()) {
        return res.status(403).json({ error: "Leads can only rename their own team." });
      }
    } else if (req.auth.role !== "admin") {
      return res.status(403).json({ error: "You don't have permission to rename teams." });
    }

    const result = await p.request()
      .input("OldName", sql.VarChar(50), oldName.trim())
      .input("NewName", sql.VarChar(50), newName.trim())
      .query(`
        UPDATE WorkPulse_Users
        SET    Team = @NewName
        WHERE  Team = @OldName
      `);
    const updated = result.rowsAffected[0];
    console.log(`[WorkPulse] ✏️  Team renamed "${oldName}" → "${newName}" (${updated} user(s) updated)`);
    res.json({ ok: true, updated });
  } catch (e) {
    console.error("[WorkPulse] POST /teams/rename:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* ══════════════════════════════════════════════════════════════
   STARTUP MIGRATION — hash any plain-text passwords in the DB
   Runs once on every server start. Safe to run repeatedly:
   bcrypt hashes start with "$2b$" so already-hashed rows are
   skipped automatically.
   ══════════════════════════════════════════════════════════════ */
async function migratePasswords() {
  try {
    const p      = await getPool();
    const result = await p.request().query(
      `SELECT ID, Password FROM WorkPulse_Users`
    );
    const rows = result.recordset;
    let migrated = 0;
    for (const row of rows) {
      const pw = row.Password || "";
      /* Skip already-hashed rows and the locked-account sentinel — never hash it,
         or anyone could log in by typing the literal placeholder string.          */
      if (pw.startsWith("$2b$") || pw.startsWith("$2a$")) continue;
      if (pw === "!!ACCOUNT_LOCKED_SET_PASSWORD!!") continue;
      const hashed = await bcrypt.hash(pw, SALT_ROUNDS);
      await p.request()
        .input("ID",       sql.VarChar(20),  row.ID)
        .input("Password", sql.VarChar(255), hashed)
        .query(`UPDATE WorkPulse_Users SET Password = @Password WHERE ID = @ID`);
      migrated++;
    }
    if (migrated > 0) {
      console.log(`[WorkPulse] 🔐 Migrated ${migrated} plain-text password(s) to bcrypt`);
    } else {
      console.log(`[WorkPulse] 🔐 All passwords already hashed — no migration needed`);
    }
  } catch (e) {
    console.warn("[WorkPulse] ⚠️  Password migration error:", e.message);
  }
}


/* ══════════════════════════════════════════════════════════════
   START — connect to DB, verify tables, migrate passwords, listen
   ══════════════════════════════════════════════════════════════ */
initDB()
  .then(() => migratePasswords())
  .then(() => {
    app.listen(PORT, () => {
      console.log("");
      console.log("🚀  WorkPulse SQL Server  →  http://localhost:" + PORT);
      console.log("📊  Database engine      →  Microsoft SQL Server (mssql)");
      console.log("📋  Tables               →  WorkPulse_Users | WorkPulse_TimeLog");
      console.log("");
    });
  })
  .catch(err => {
    console.error("[WorkPulse] ❌ Database connection failed:", err.message);
    console.error("            → Check DB_CONFIG at the top of server.cjs");
    process.exit(1);
  });

/* ── 404 handler — block probing of undefined routes ── */
app.use((req, res) => {
  res.status(404).json({ error: "Not found" });
});

/* ── Global error handler — catches any unhandled Express errors ─────────
   NEVER expose stack traces or internal details to clients.                */
app.use((err, req, res, next) => {
  console.error("[WorkPulse] ❌ Unhandled error:", err.message);
  /* Always return a generic message — even in dev, don't leak internals */
  res.status(err.status || 500).json({ error: "Internal server error" });
});

/* ── Graceful shutdown — release DB pool on Ctrl+C ── */
process.on("SIGINT",  () => { if (pool) pool.close(); process.exit(0); });
process.on("SIGTERM", () => { if (pool) pool.close(); process.exit(0); });

/* ── Catch uncaught exceptions so the process doesn't crash silently ── */
process.on("uncaughtException", err => {
  console.error("[WorkPulse] ❌ Uncaught exception:", err.message);
  if (pool) pool.close();
  process.exit(1);
});
process.on("unhandledRejection", reason => {
  console.error("[WorkPulse] ❌ Unhandled rejection:", reason);
});
