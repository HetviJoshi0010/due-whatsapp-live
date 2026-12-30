const { Pool } = require("pg");

const pool = new Pool({
  connectionString: process.env.DATABASE_URL,
  ssl: process.env.DATABASE_SSL === "false" ? false : { rejectUnauthorized: false }
});

async function initDb() {
  await pool.query(`
    CREATE TABLE IF NOT EXISTS reminders (
      id SERIAL PRIMARY KEY,
      contact_name TEXT NOT NULL,
      number TEXT NOT NULL,
      due_date TEXT NOT NULL,
      payment_status TEXT NOT NULL DEFAULT 'pending',
      msg_status TEXT NOT NULL DEFAULT 'pending',
      auto_send BOOLEAN NOT NULL DEFAULT TRUE,
      error_msg TEXT,
      sent_at TIMESTAMPTZ,
      UNIQUE(number, due_date)
    );
  `);

  await pool.query(`
    ALTER TABLE reminders
    ADD COLUMN IF NOT EXISTS auto_send BOOLEAN NOT NULL DEFAULT TRUE;
  `);
}

module.exports = { pool, initDb };
