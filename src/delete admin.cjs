const sql = require("mssql");

const config = {
  user:     "PyAiapp",
  password: "Aiuser123",
  server:   "192.168.7.14",
  database: "AIDB",
  port:     1433,
  options:  { encrypt: false, trustServerCertificate: true },
};

sql.connect(config)
  .then(pool => pool.request().query("DELETE FROM WorkPulse_Users WHERE ID = 'admin1'"))
  .then(result => {
    console.log("✅ Deleted admin1 row. Rows affected:", result.rowsAffected[0]);
    process.exit(0);
  })
  .catch(err => {
    console.error("❌ Error:", err.message);
    process.exit(1);
  });