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
      entry_key TEXT,
      error_msg TEXT,
      sent_at TIMESTAMPTZ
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
    "ALTER TABLE reminders ADD COLUMN IF NOT EXISTS entry_key TEXT;",
    "ALTER TABLE reminders DROP CONSTRAINT IF EXISTS reminders_number_due_date_key;"
  ];

  for (const q of alterQueries) {
    await pool.query(q);
  }

  await pool.query(`
    UPDATE reminders
    SET entry_key = LOWER(
      TRIM(COALESCE(party_name, contact_name, '')) || '|' ||
      TRIM(COALESCE(stock_id, '')) || '|' ||
      TRIM(COALESCE(due_date, '')) || '|' ||
      CASE WHEN COALESCE(TRIM(stock_id), '') = ''
           THEN TRIM(COALESCE(broker_no, '')) || '|' || TRIM(COALESCE(sale_person_no, ''))
           ELSE ''
      END
    )
    WHERE entry_key IS NULL OR entry_key = '';
  `);

  await pool.query(`
    DELETE FROM reminders a
    USING reminders b
    WHERE a.id < b.id
      AND a.entry_key = b.entry_key;
  `);

  await pool.query(`
    CREATE UNIQUE INDEX IF NOT EXISTS reminders_entry_key_idx
    ON reminders (entry_key);
  `);

  await pool.query(`
    CREATE TABLE IF NOT EXISTS message_logs (
      id SERIAL PRIMARY KEY,
      reminder_id INTEGER REFERENCES reminders(id) ON DELETE SET NULL,
      party_name TEXT,
      stock_id TEXT,
      due_date TEXT,
      balance_rs NUMERIC(14, 2) DEFAULT 0,
      recipient_role TEXT NOT NULL,
      recipient_number TEXT NOT NULL,
      send_mode TEXT NOT NULL DEFAULT 'manual',
      status TEXT NOT NULL,
      error_msg TEXT,
      preview_msg TEXT,
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );
  `);
}

module.exports = { pool, initDb };
