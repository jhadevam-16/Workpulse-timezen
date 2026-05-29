const express  = require("express");
const sql      = require("mssql");
const cors     = require("cors");
const bcrypt   = require("bcrypt");

const SALT_ROUNDS = 12;   // bcrypt work factor

const app  = express();
const PORT = 3001;

app.use(cors());
app.use(express.json({ limit: "5mb" }));

/* ══════════════════════════════════════════════════════════════
   DATABASE CONFIG — fill in your SQL Server details below
   ══════════════════════════════════════════════════════════════ */
const DB_CONFIG = {
  user:     "PyAiapp",      // SQL Server login
  password: "Aiuser123",      // SQL Server password
  server:   "192.168.7.14",       // e.g. "localhost" | "SERVER\\INSTANCE"
  database: "AIDB",            // must exist in advance
  port:     1433,
  options: {
    encrypt:               false,     // true for Azure SQL, false for on-premise
    trustServerCertificate: true,     // true for local / self-signed certs
    enableArithAbort:       true,
  },
  pool: { max: 10, min: 0, idleTimeoutMillis: 30000 },
};
/* ══════════════════════════════════════════════════════════════ */

/* ── Connection pool (singleton) ── */
let pool;
async function getPool() {
  if (!pool) pool = await sql.connect(DB_CONFIG);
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
      Task_Type      VARCHAR(100)  NULL,
      Destination    VARCHAR(150)  NULL,
      Description    NVARCHAR(MAX) NULL,
      Submitted_At   DATETIME2     NOT NULL DEFAULT GETUTCDATE(),
      CONSTRAINT FK_TimeLog_User
        FOREIGN KEY (Email_ID) REFERENCES WorkPulse_Users(Email)
        ON UPDATE CASCADE ON DELETE NO ACTION
    )
  `);

  /* ── WorkPulse_Teams ── */
  await p.request().query(`
    IF NOT EXISTS (
      SELECT 1 FROM INFORMATION_SCHEMA.TABLES
      WHERE TABLE_NAME = 'WorkPulse_Teams'
    )
    CREATE TABLE WorkPulse_Teams (
      Lead_ID    VARCHAR(20)  NOT NULL PRIMARY KEY,  -- matches static LEADS id (l1, l2, ...)
      Team_Name  VARCHAR(50)  NOT NULL,
      Updated_At DATETIME2    NOT NULL DEFAULT GETUTCDATE()
    )
  `);

  console.log("[WorkPulse] ✅ Tables verified: WorkPulse_Users, WorkPulse_TimeLog, WorkPulse_Teams");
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

/* GET /api/timelog  →  all rows as JSON */
app.get("/api/timelog", async (req, res) => {
  try {
    const p      = await getPool();
    const result = await p.request().query(
      `SELECT * FROM WorkPulse_TimeLog ORDER BY ID DESC`
    );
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
  const { name, email, date, location, minutes, project, task, destination, description } = req.body;

  if (!email || !date) return res.status(400).json({ error: "email and date are required" });

  try {
    const p      = await getPool();
    const result = await p.request()
      .input("Name",          sql.VarChar(100),      name        || "")
      .input("Email_ID",      sql.VarChar(150),      email       || "")
      .input("Date",          sql.Date,              date        || "")
      .input("Location",      sql.VarChar(100),      location    || "")
      .input("Minutes_Worked",sql.Int,               parseInt(minutes) || 0)
      .input("Project_Name",  sql.VarChar(150),      project     || "")
      .input("Task_Type",     sql.VarChar(100),      task        || "")
      .input("Destination",   sql.VarChar(150),      destination || "")
      .input("Description",   sql.NVarChar(sql.MAX), description || "")
      .query(`
        INSERT INTO WorkPulse_TimeLog
          (Name, Email_ID, Date, Location, Minutes_Worked,
           Project_Name, Task_Type, Destination, Description)
        OUTPUT INSERTED.ID
        VALUES
          (@Name, @Email_ID, @Date, @Location, @Minutes_Worked,
           @Project_Name, @Task_Type, @Destination, @Description)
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
  const { id, location, minutes, project, task, destination, description, date } = req.body;

  if (!id) return res.status(400).json({ error: "id (integer PK) is required" });

  try {
    const p      = await getPool();
    const result = await p.request()
      .input("ID",            sql.Int,               parseInt(id))
      .input("Location",      sql.VarChar(100),      location    || "")
      .input("Minutes_Worked",sql.Int,               parseInt(minutes) || 0)
      .input("Project_Name",  sql.VarChar(150),      project     || "")
      .input("Task_Type",     sql.VarChar(100),      task        || "")
      .input("Destination",   sql.VarChar(150),      destination || "")
      .input("Description",   sql.NVarChar(sql.MAX), description || "")
      .input("Date",          sql.Date,              date        || "")
      .query(`
        UPDATE WorkPulse_TimeLog SET
          Location       = @Location,
          Minutes_Worked = @Minutes_Worked,
          Project_Name   = @Project_Name,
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
    const p      = await getPool();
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

/* POST /api/timelog/clear  →  delete ALL rows */
app.post("/api/timelog/clear", async (req, res) => {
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
    const p      = await getPool();
    const result = await p.request().query(`
      SELECT Name, Email_ID, Date, Location, Minutes_Worked,
             Project_Name, Task_Type, Destination, Description, Submitted_At
      FROM WorkPulse_TimeLog ORDER BY ID ASC
    `);

    const esc = v => {
      const s = String(v ?? "").replace(/"/g, '""').replace(/\r\n|\r|\n/g, " ");
      return `"${s}"`;
    };

    const header = "Name,Email_ID,Date,Location,Minutes_Worked,Project_Name,Task_Type,Destination,Description,Submitted_At\r\n";
    const rows   = result.recordset.map(r =>
      [esc(r.Name), esc(r.Email_ID), esc(fmtDate(r.Date)), esc(r.Location),
       esc(r.Minutes_Worked), esc(r.Project_Name), esc(r.Task_Type),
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

/* GET /api/users  →  all users as JSON */
app.get("/api/users", async (req, res) => {
  try {
    const p      = await getPool();
    const result = await p.request().query(`SELECT * FROM WorkPulse_Users`);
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
app.post("/api/users/sync", async (req, res) => {
  const { users } = req.body;
  if (!Array.isArray(users) || users.length === 0) {
    return res.status(400).json({ error: "users array (non-empty) required" });
  }

  try {
    const p = await getPool();

    /* Step 1 — delete users removed from the app */
    const safeIds = users.map(u => `'${String(u.id).replace(/'/g, "''")}'`).join(",");
    await p.request().query(
      `DELETE FROM WorkPulse_Users WHERE ID NOT IN (${safeIds})`
    );

    /* Step 2 — upsert every user via MERGE
       WHEN MATCHED: update every non-password field only
       WHEN NOT MATCHED: this path should not be reached via sync
         (new users must go through /api/users/add which hashes the pw).
         As a safety net we insert with a locked placeholder password. */
    for (const u of users) {
      await p.request()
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
            /* Password is intentionally excluded — never overwritten here */
          WHEN NOT MATCHED THEN
            /* Should not happen in normal flow — new users go via /api/users/add */
            /* Insert with a locked password so the row is not login-able until
               a proper password is set via /api/users/update-password */
            INSERT (ID, Full_Name, Email, Password, Role, Team,
                    Position, Status, Created_By, Lead_ID, Emp_ID, Avatar)
            VALUES (source.ID, source.Full_Name, source.Email,
                    '!!ACCOUNT_LOCKED_SET_PASSWORD!!',
                    source.Role, source.Team, source.Position, source.Status,
                    source.Created_By, source.Lead_ID, source.Emp_ID, source.Avatar);
        `);
    }

    console.log(`[WorkPulse] 🔄 Synced ${users.length} users to WorkPulse_Users`);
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

/* POST /api/users/update-password
   Update a single user's password (hashed).                     */
app.post("/api/users/update-password", async (req, res) => {
  const { id, newPassword } = req.body;
  if (!id || !newPassword) return res.status(400).json({ error: "id and newPassword required" });

  try {
    const p        = await getPool();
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


/* POST /api/auth/login
   Validates email + plain-text password against the bcrypt hash
   stored in the DB.  Returns the user record (without password)
   on success, or 401 on failure.                                */
app.post("/api/auth/login", async (req, res) => {
  const { email, password } = req.body;
  if (!email || !password) return res.status(400).json({ error: "email and password required" });

  try {
    const p      = await getPool();
    const result = await p.request()
      .input("Email", sql.VarChar(150), email.trim().toLowerCase())
      .query(`SELECT * FROM WorkPulse_Users WHERE LOWER(Email) = @Email`);

    const row = result.recordset[0];
    if (!row) {
      console.log(`[WorkPulse] Login failed — no user found for email: ${email}`);
      return res.status(401).json({ error: "Invalid email or password" });
    }

    console.log(`[WorkPulse] Login attempt for: ${row.Email} | hash starts: ${(row.Password || "").slice(0, 7)}`);

    const match = await bcrypt.compare(password, row.Password);
    console.log(`[WorkPulse] bcrypt.compare result: ${match}`);

    if (!match) return res.status(401).json({ error: "Invalid email or password" });

    /* Return the user record, never the password hash */
    res.json({
      ok:   true,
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
    res.status(500).json({ error: e.message });
  }
});


/* GET /api/teams/names
   Returns { teams: [{ leadId, teamName }] } from WorkPulse_Teams.
   This table is keyed by the static Lead_ID (l1, l2, …) and is
   the single source of truth for renamed team names.
   Returns empty array on first run — client will call /teams/seed. */
app.get("/api/teams/names", async (req, res) => {
  try {
    const p      = await getPool();
    const result = await p.request().query(
      `SELECT Lead_ID AS leadId, Team_Name AS teamName FROM WorkPulse_Teams`
    );
    res.json({ teams: result.recordset });
  } catch (e) {
    console.error("[WorkPulse] GET /teams/names:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* POST /api/teams/seed
   Called by TeamsPage on first mount when WorkPulse_Teams is empty.
   Inserts the initial (leadId → teamName) rows WITHOUT overwriting
   any existing row — so a prior rename is never rolled back.
   Body: { teams: [{ leadId, teamName }] }                          */
app.post("/api/teams/seed", async (req, res) => {
  const { teams } = req.body;
  if (!Array.isArray(teams) || teams.length === 0)
    return res.status(400).json({ error: "teams array required" });

  try {
    const p = await getPool();
    for (const { leadId, teamName } of teams) {
      if (!leadId || !teamName) continue;
      await p.request()
        .input("LeadID",   sql.VarChar(20), leadId)
        .input("TeamName", sql.VarChar(50), teamName)
        .query(`
          IF NOT EXISTS (SELECT 1 FROM WorkPulse_Teams WHERE Lead_ID = @LeadID)
            INSERT INTO WorkPulse_Teams (Lead_ID, Team_Name)
            VALUES (@LeadID, @TeamName)
        `);
    }
    console.log(`[WorkPulse] 🌱 Seeded WorkPulse_Teams (${teams.length} leads)`);
    res.json({ ok: true });
  } catch (e) {
    console.error("[WorkPulse] POST /teams/seed:", e.message);
    res.status(500).json({ error: e.message });
  }
});

/* POST /api/teams/rename
   Renames a team in WorkPulse_Users AND persists the new name in
   WorkPulse_Teams (keyed by the static leadId from the frontend).
   Body: { oldName: "Engineering", newName: "Platform", leadId: "l1" }
   Returns: { ok: true, updated: <rowsAffected> }                    */
app.post("/api/teams/rename", async (req, res) => {
  const { oldName, newName, leadId } = req.body;
  if (!oldName || !newName) {
    return res.status(400).json({ error: "oldName and newName are required" });
  }
  if (oldName.trim() === newName.trim()) {
    return res.status(400).json({ error: "New name must differ from old name" });
  }
  try {
    const p      = await getPool();

    /* 1 — Update every user whose Team matches the old name */
    const result = await p.request()
      .input("OldName", sql.VarChar(50), oldName.trim())
      .input("NewName", sql.VarChar(50), newName.trim())
      .query(`
        UPDATE WorkPulse_Users
        SET    Team = @NewName
        WHERE  Team = @OldName
      `);
    const updated = result.rowsAffected[0];

    /* 2 — Persist the rename in WorkPulse_Teams so the correct name is
            returned by GET /teams/names on every future TeamsPage mount. */
    if (leadId) {
      await p.request()
        .input("LeadID",   sql.VarChar(20), leadId)
        .input("TeamName", sql.VarChar(50), newName.trim())
        .query(`
          MERGE WorkPulse_Teams AS target
          USING (VALUES (@LeadID, @TeamName)) AS source (Lead_ID, Team_Name)
          ON target.Lead_ID = source.Lead_ID
          WHEN MATCHED     THEN UPDATE SET Team_Name  = source.Team_Name,
                                           Updated_At = GETUTCDATE()
          WHEN NOT MATCHED THEN INSERT (Lead_ID, Team_Name)
                                VALUES (source.Lead_ID, source.Team_Name);
        `);
    }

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
      /* Skip already-hashed rows */
      if (pw.startsWith("$2b$") || pw.startsWith("$2a$")) continue;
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
