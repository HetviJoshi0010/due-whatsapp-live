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

  // Backfill entry_key for existing rows (Stock Id + Due Date, or fallback to numbers)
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

  // Remove duplicates keeping the latest row per entry_key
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

  // Message logs table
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
```[cite: 11]

---

### 2. `server.js` (Replace `server_5.js` with this)
```javascript
const fs = require("fs");
const express = require("express");
const session = require("express-session");
const multer = require("multer");
const XLSX = require("xlsx");
const { pool, initDb } = require("./db");

const app = express();
const PORT = process.env.PORT || 3000;
const APP_PASSWORD = process.env.APP_PASSWORD || "change-me";
const upload = multer({ dest: "/tmp/uploads", limits: { fileSize: 5 * 1024 * 1024 } });

app.use(express.json());
app.use(
  session({
    name: "due_sid",
    secret: process.env.SESSION_SECRET || "change-session-secret",
    resave: false,
    saveUninitialized: false,
    cookie: { httpOnly: true, sameSite: "lax" }
  })
);

function requireAuth(req, res, next) {
  if (!req.session.authed) return res.status(401).json({ error: "Login required" });
  next();
}

app.post("/api/login", (req, res) => {
  if (req.body?.password !== APP_PASSWORD) {
    return res.status(401).json({ error: "Wrong password" });
  }
  req.session.authed = true;
  res.json({ ok: true });
});

function normalizeDate(val) {
  if (!val) return "";
  if (val instanceof Date && !isNaN(val.getTime())) {
    return val.toISOString().slice(0, 10);
  }
  if (typeof val === "number") {
    const d = XLSX.SSF.parse_date_code(val);
    if (d?.y && d?.m && d?.d) {
      return `${String(d.y).padStart(4, "0")}-${String(d.m).padStart(2, "0")}-${String(d.d).padStart(2, "0")}`;
    }
  }
  const s = String(val).trim();
  const m = s.match(/^(\d{2})[-/](\d{2})[-/](\d{4})$/);
  if (m) return `${m[3]}-${m[2]}-${m[1]}`;
  const iso = s.slice(0, 10);
  return /^\d{4}-\d{2}-\d{2}$/.test(iso) ? iso : "";
}

function cleanNumber(raw) {
  if (raw === null || raw === undefined || raw === "") return "";
  const str = typeof raw === "number" ? String(Math.round(raw)) : String(raw);
  const digits = str.replace(/\D/g, "");
  if (!digits) return "";
  return digits.length === 10 ? `91${digits}` : digits;
}

function parseAmount(raw) {
  if (raw === null || raw === undefined || raw === "") return 0;
  const n = Number(String(raw).replace(/[^0-9.-]/g, ""));
  return Number.isFinite(n) ? n : 0;
}

function formatINR(num) {
  return Number(num || 0).toLocaleString("en-IN", { maximumFractionDigits: 0 });
}

function isDonePayment(raw, balance) {
  const s = String(raw || "").trim().toLowerCase();
  if (["paid", "done", "received", "clear", "cleared"].includes(s)) return true;
  if (balance !== undefined && Number(balance) <= 0) return true;
  return false;
}

function getSalespersonMap() {
  const map = {};
  const raw = process.env.SALESPERSON_NUMBERS || "";
  for (const part of raw.split(",")) {
    const [name, num] = part.split("=").map((x) => (x || "").trim());
    if (name && num) {
      map[name.toLowerCase()] = cleanNumber(num);
    }
  }
  return map;
}

function todayIST() {
  return new Intl.DateTimeFormat("en-CA", { timeZone: "Asia/Kolkata" }).format(new Date());
}

function calcOverdueDays(dueDateStr, fallbackOverdue) {
  if (dueDateStr) {
    const today = new Date(`${todayIST()}T00:00:00Z`);
    const due = new Date(`${dueDateStr}T00:00:00Z`);
    const diff = Math.floor((today - due) / (1000 * 60 * 60 * 24));
    if (diff >= 0) return diff;
  }
  const n = Number(fallbackOverdue);
  if (Number.isFinite(n) && n < 0) return Math.abs(Math.round(n));
  return 0;
}

function buildEntryKey({ party, stockId, dueDate, brokerNo, salePersonNo }) {
  const p = String(party || "").trim().toLowerCase();
  const s = String(stockId || "").trim().toLowerCase();
  const d = String(dueDate || "").trim();
  if (s) return `${p}|${s}|${d}`;
  return `${p}||${d}|${cleanNumber(brokerNo)}|${cleanNumber(salePersonNo)}`;
}

function buildReminderText(row) {
  const party = row.party_name || row.contact_name || "Customer";
  const stockId = row.stock_id || "-";
  const amount = formatINR(row.balance_rs);
  const overdue = calcOverdueDays(row.due_date, row.overdue_days);
  return `TANTEJ DIAMOND ACCOUNT: ${party} na Stock Id ${stockId} nu Rs. ${amount} baki che, ${overdue} divas overdue che. Aaje payment clear kari aapjo.`;
}

async function insertMessageLog({ row, recipientRole, recipientNumber, sendMode, status, errorMsg = null }) {
  await pool.query(
    `
    INSERT INTO message_logs (
      reminder_id, party_name, stock_id, due_date, balance_rs,
      recipient_role, recipient_number, send_mode, status, error_msg, preview_msg
    )
    VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11)
    `,
    [
      row.id,
      row.party_name || row.contact_name,
      row.stock_id || "",
      row.due_date,
      row.balance_rs || 0,
      recipientRole,
      recipientNumber,
      sendMode,
      status,
      errorMsg ? String(errorMsg).slice(0, 300) : null,
      buildReminderText(row)
    ]
  );
}

async function sendWhatsAppMessage({ number, row }) {
  const textMsg = buildReminderText(row);
  if (process.env.WA_DRY_RUN === "true") {
    console.log(`[DRY RUN] To ${number}: ${textMsg}`);
    return;
  }

  const token = process.env.WA_CLOUD_TOKEN;
  const phoneId = process.env.WA_PHONE_NUMBER_ID;
  const template = process.env.WA_TEMPLATE_NAME || "due_date_reminder";

  if (!token || !phoneId) throw new Error("WA_CLOUD_TOKEN or WA_PHONE_NUMBER_ID missing");

  const party = row.party_name || row.contact_name || "Customer";
  const stockId = row.stock_id || "-";
  const amount = formatINR(row.balance_rs);
  const overdue = String(calcOverdueDays(row.due_date, row.overdue_days));

  const res = await fetch(`https://graph.facebook.com/v21.0/${phoneId}/messages`, {
    method: "POST",
    headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
    body: JSON.stringify({
      messaging_product: "whatsapp",
      to: number,
      type: "template",
      template: {
        name: template,
        language: { code: "en" },
        components: [
          {
            type: "body",
            parameters: [
              { type: "text", text: party },
              { type: "text", text: stockId },
              { type: "text", text: amount },
              { type: "text", text: overdue }
            ]
          }
        ]
      }
    })
  });

  if (!res.ok) throw new Error(`WA ${res.status}: ${await res.text()}`);
}

function getRecipients(row) {
  const list = [];
  const brokerNo = cleanNumber(row.broker_no);
  const salePersonNo = cleanNumber(row.sale_person_no);

  if (brokerNo) list.push({ role: "Broker", name: row.broker_name || "Broker", number: brokerNo });
  if (salePersonNo) list.push({ role: "Sale Person", name: row.sale_person || "Sale Person", number: salePersonNo });

  const seen = new Set();
  const unique = [];
  for (const r of list) {
    if (!seen.has(r.number)) {
      seen.add(r.number);
      unique.push(r);
    }
  }
  return unique;
}

async function deliverReminderRow(row, sendMode = "manual") {
  const recipients = getRecipients(row);
  if (recipients.length === 0) {
    const errMsg = "Neither Broker No nor Sale Person No found";
    await insertMessageLog({
      row,
      recipientRole: "None",
      recipientNumber: "-",
      sendMode,
      status: "failed",
      errorMsg: errMsg
    });
    throw new Error(errMsg);
  }

  let okCount = 0;
  const errors = [];

  for (const rec of recipients) {
    try {
      await sendWhatsAppMessage({ number: rec.number, row });
      okCount++;
      await insertMessageLog({
        row,
        recipientRole: rec.role,
        recipientNumber: rec.number,
        sendMode,
        status: process.env.WA_DRY_RUN === "true" ? "dry_run" : "sent"
      });
    } catch (err) {
      errors.push(`${rec.role} (${rec.number}): ${err.message}`);
      await insertMessageLog({
        row,
        recipientRole: rec.role,
        recipientNumber: rec.number,
        sendMode,
        status: "failed",
        errorMsg: err.message
      });
    }
  }

  if (okCount === 0) {
    throw new Error(errors.join(" | "));
  }

  await pool.query(
    "UPDATE reminders SET msg_status = 'sent', error_msg = $1, sent_at = NOW() WHERE id = $2",
    [errors.length ? errors.join(" | ").slice(0, 300) : null, row.id]
  );
}

app.post("/api/upload", requireAuth, upload.single("excelFile"), async (req, res) => {
  const client = await pool.connect();
  try {
    if (!req.file) return res.status(400).json({ error: "Excel file required" });
    const wb = XLSX.readFile(req.file.path);
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
    fs.unlinkSync(req.file.path);

    const spMap = getSalespersonMap();
    let count = 0;
    await client.query("BEGIN");

    for (const r of rows) {
      const lower = Object.fromEntries(Object.entries(r).map(([k, v]) => [k.trim().toLowerCase(), v]));

      const party = String(lower.party || lower["contact name"] || lower.contactname || lower.name || "").trim();
      const brokerName = String(lower.broker || "").trim();
      const brokerNo = cleanNumber(lower["broker no"] || lower["broker mobile"] || lower.brokerno || "");
      const salePerson = String(lower["sale person"] || lower.salesperson || lower["sales person"] || "").trim();
      let salePersonNo = cleanNumber(
        lower["sale person no"] || lower["salesperson no"] || lower["sale person phone"] || ""
      );
      if (!salePersonNo && salePerson && spMap[salePerson.toLowerCase()]) {
        salePersonNo = spMap[salePerson.toLowerCase()];
      }

      const dueDate = normalizeDate(lower["due dt"] || lower["due date"] || lower.duedate || "");
      const stockId = String(lower["stock id"] || lower.stockid || "").trim();
      const balanceRs = parseAmount(lower["balance(rs)"] ?? lower.balance ?? lower["amount(rs)"] ?? 0);
      const rawOverdue = lower["over due"] ?? lower.overdue ?? 0;
      const overdueDays = calcOverdueDays(dueDate, rawOverdue);

      if (!party || !dueDate) continue;

      const done = isDonePayment(lower["payment status"] || lower.payment || lower.status || "", balanceRs);
      const payStatus = done ? "done" : "pending";
      const msgStatus = done ? "stopped" : "pending";
      const primaryNumber = brokerNo || salePersonNo || cleanNumber(lower["party no"] || lower.number || "");
      const entryKey = buildEntryKey({ party, stockId, dueDate, brokerNo, salePersonNo });

      await client.query(
        `
        INSERT INTO reminders (
          contact_name, party_name, number, due_date,
          broker_name, broker_no, sale_person, sale_person_no,
          balance_rs, overdue_days, stock_id, entry_key,
          payment_status, msg_status, auto_send
        )
        VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13,$14,TRUE)
        ON CONFLICT (entry_key) DO UPDATE SET
          contact_name = EXCLUDED.contact_name,
          party_name = EXCLUDED.party_name,
          number = EXCLUDED.number,
          broker_name = EXCLUDED.broker_name,
          broker_no = EXCLUDED.broker_no,
          sale_person = EXCLUDED.sale_person,
          sale_person_no = EXCLUDED.sale_person_no,
          balance_rs = EXCLUDED.balance_rs,
          overdue_days = EXCLUDED.overdue_days,
          stock_id = EXCLUDED.stock_id,
          payment_status = EXCLUDED.payment_status,
          msg_status = CASE
            WHEN EXCLUDED.payment_status = 'done' THEN 'stopped'
            WHEN reminders.msg_status = 'sent' AND ABS(COALESCE(reminders.balance_rs, 0) - EXCLUDED.balance_rs) < 0.01 THEN 'sent'
            ELSE 'pending'
          END,
          error_msg = NULL
        `,
        [
          party,
          party,
          primaryNumber,
          dueDate,
          brokerName,
          brokerNo,
          salePerson,
          salePersonNo,
          balanceRs,
          overdueDays,
          stockId,
          entryKey,
          payStatus,
          msgStatus
        ]
      );
      count++;
    }

    await client.query("COMMIT");
    res.json({ ok: true, count });
  } catch (err) {
    await client.query("ROLLBACK");
    res.status(500).json({ error: err.message });
  } finally {
    client.release();
  }
});

app.get("/api/reminders", requireAuth, async (req, res) => {
  const { rows } = await pool.query("SELECT * FROM reminders ORDER BY due_date ASC, id ASC");
  res.json({ rows });
});

app.get("/api/logs", requireAuth, async (req, res) => {
  const { rows } = await pool.query("SELECT * FROM message_logs ORDER BY created_at DESC, id DESC LIMIT 200");
  res.json({ rows });
});

app.post("/api/reminders/:id/done", requireAuth, async (req, res) => {
  const { rows } = await pool.query("SELECT * FROM reminders WHERE id = $1", [req.params.id]);
  const row = rows[0];
  if (!row) return res.status(404).json({ error: "Not found" });

  const nextDone = row.payment_status === "done" ? "pending" : "done";
  const nextMsg = nextDone === "done" ? "stopped" : row.sent_at ? "sent" : "pending";

  await pool.query("UPDATE reminders SET payment_status = $1, msg_status = $2 WHERE id = $3", [
    nextDone,
    nextMsg,
    row.id
  ]);
  res.json({ ok: true, payment_status: nextDone, msg_status: nextMsg });
});

app.post("/api/reminders/:id/toggle", requireAuth, async (req, res) => {
  const { rows } = await pool.query("SELECT * FROM reminders WHERE id = $1", [req.params.id]);
  const row = rows[0];
  if (!row) return res.status(404).json({ error: "Not found" });

  const nextAutoSend = !row.auto_send;
  await pool.query("UPDATE reminders SET auto_send = $1 WHERE id = $2", [nextAutoSend, row.id]);
  res.json({ ok: true, auto_send: nextAutoSend });
});

app.post("/api/reminders/bulk-toggle", requireAuth, async (req, res) => {
  const autoSend = Boolean(req.body?.auto_send);
  const result = await pool.query("UPDATE reminders SET auto_send = $1", [autoSend]);
  res.json({ ok: true, auto_send: autoSend, updated: result.rowCount });
});

async function handleManualSend(req, res) {
  const { rows } = await pool.query("SELECT * FROM reminders WHERE id = $1", [req.params.id]);
  const row = rows[0];
  if (!row) return res.status(404).json({ error: "Not found" });
  if (row.payment_status === "done") return res.status(400).json({ error: "Payment done — message stopped" });

  try {
    await deliverReminderRow(row, "manual");
    res.json({ ok: true });
  } catch (err) {
    await pool.query("UPDATE reminders SET msg_status = 'failed', error_msg = $1 WHERE id = $2", [
      err.message.slice(0, 300),
      row.id
    ]);
    res.status(500).json({ error: err.message });
  }
}

app.post("/api/reminders/:id/send", requireAuth, handleManualSend);
app.post("/api/reminders/:id/test", requireAuth, handleManualSend);

app.post("/api/reminders/send-all", requireAuth, async (req, res) => {
  const { rows } = await pool.query(
    `
    SELECT * FROM reminders
    WHERE payment_status != 'done'
      AND auto_send = TRUE
      AND msg_status IN ('pending', 'failed')
    ORDER BY due_date ASC, id ASC
    `
  );

  let sent = 0;
  let failed = 0;
  const errors = [];

  for (const row of rows) {
    try {
      await deliverReminderRow(row, "bulk");
      sent++;
    } catch (err) {
      failed++;
      errors.push(`${row.party_name || row.contact_name}: ${err.message}`);
      await pool.query("UPDATE reminders SET msg_status = 'failed', error_msg = $1 WHERE id = $2", [
        err.message.slice(0, 300),
        row.id
      ]);
    }
  }

  res.json({
    ok: true,
    total: rows.length,
    sent,
    failed,
    error: errors.slice(0, 3).join(" | ")
  });
});

app.use(express.static("public"));

initDb()
  .then(() => app.listen(PORT, () => console.log(`Listening on ${PORT}`)))
  .catch((err) => {
    console.error("DB init failed:", err);
    process.exit(1);
  });
```[cite: 12]

### Same-Day Payment + New Purchase Kevi Rite Chalase
* **Juno paid bill (`Balance = 0` ke `Mark Done`):** `payment_status = 'done'` ane `msg_status = 'stopped'` rahshe[cite: 11, 12].
* **Navu purchase (navo `Stock Id` ke `Due Dt`):** `entry_key` alag padse, etle navi row banse ane `pending` thashe[cite: 11, 12].
* **E j bill ni balance badlay:** `ON CONFLICT (entry_key) DO UPDATE` thi balance update thashe ane `msg_status` fari `pending` thashe[cite: 11, 12].
* **Logs check:** `/api/logs` par Broker/Sale Person wise `sent`, `dry_run`, ane `failed` logs save thashe[cite: 11, 12].
