
const fs = require("fs");
const path = require("path");
const pool = require("./db");

async function initializeDatabase() {
  let client;

  try {
    client = await pool.connect();

    // منع تشغيل migrations بالتزامن
    await client.query(
      "SELECT pg_advisory_lock(188410)"
    );

    const sqlPath = path.join(__dirname, "Database.sql");

    if (!fs.existsSync(sqlPath)) {
      throw new Error(`Database.sql not found at: ${sqlPath}`);
    }

    await client.query(
      fs.readFileSync(sqlPath, "utf8")
    );

    await client.query(`
      CREATE TABLE IF NOT EXISTS schema_migrations (
        filename TEXT PRIMARY KEY,
        applied_at TIMESTAMPTZ DEFAULT NOW()
      )
    `);

    const migrationsDir = path.join(
      __dirname,
      "migrations"
    );

    if (fs.existsSync(migrationsDir)) {
      const files = fs
        .readdirSync(migrationsDir)
        .filter((file) => file.endsWith(".sql"))
        .sort();

      for (const file of files) {
        const existing = await client.query(
          `
          SELECT filename
          FROM schema_migrations
          WHERE filename = $1
          `,
          [file]
        );

        if (existing.rowCount) continue;

        const sql = fs.readFileSync(
          path.join(migrationsDir, file),
          "utf8"
        );

        // ملفات migration السابقة تحتوي BEGIN وCOMMIT
        const migrationBody = sql
          .replace(/^\s*BEGIN\s*;/i, "")
          .replace(/COMMIT\s*;\s*$/i, "");

        try {
          await client.query("BEGIN");

          await client.query(migrationBody);

          await client.query(
            `
            INSERT INTO schema_migrations (filename)
            VALUES ($1)
            `,
            [file]
          );

          await client.query("COMMIT");

          console.log(`Migration applied: ${file}`);
        } catch (error) {
          await client.query("ROLLBACK");
          throw error;
        }
      }
    }

    console.log("Database initialized successfully");
  } catch (error) {
    console.error("Database initialization failed:");
    console.error(error.message);
    throw error;
  } finally {
    if (client) {
      try {
        await client.query(
          "SELECT pg_advisory_unlock(188410)"
        );
      } finally {
        client.release();
      }
    }
  }
}

module.exports = initializeDatabase;
