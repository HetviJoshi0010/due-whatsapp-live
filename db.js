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
      party_name TEXT,
      broker_name TEXT,
      broker_no TEXT,
      sale_person TEXT,
      sale_person_no TEXT,
      balance_rs NUMERIC(14, 2) DEFAULT 0,
      overdue_days INTEGER DEFAULT 0,
      stock_id TEXT,
      error_msg TEXT,
      sent_at TIMESTAMPTZ,
      UNIQUE(number, due_date)
    );
  `);

  const alterQueries = [
    "ALTER TABLE reminders ADD COLUMN IF NOT EXISTS auto_send BOOLEAN NOT NULL DEFAULT TRUE;",
    "ALTER TABLE reminders ADD COLUMN IF NOT EXISTS party_name TEXT;",
    "ALTER TABLE reminders ADD COLUMN IF NOT EXISTS broker_name TEXT;",
    "ALTER TABLE reminders ADD COLUMN IF NOT EXISTS broker_no TEXT;",
    "ALTER TABLE reminders ADD COLUMN IF NOT EXISTS sale_person TEXT;",
    "ALTER TABLE reminders ADD COLUMN IF NOT EXISTS sale_person_no TEXT;",
    "ALTER TABLE reminders ADD COLUMN IF NOT EXISTS balance_rs NUMERIC(14, 2) DEFAULT 0;",
    "ALTER TABLE reminders ADD COLUMN IF NOT EXISTS overdue_days INTEGER DEFAULT 0;",
    "ALTER TABLE reminders ADD COLUMN IF NOT EXISTS stock_id TEXT;",
    "ALTER TABLE reminders DROP CONSTRAINT IF EXISTS reminders_number_due_date_key;"
  ];

  for (const q of alterQueries) {
    await pool.query(q);
  }
}

module.exports = { pool, initDb };
