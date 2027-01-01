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
```[cite: 11]

---

### 2. `server.js`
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

app.get("/api/config", requireAuth, (req, res) => {
  res.json({
    brandName: process.env.APP_BRAND_NAME || "Due Date WhatsApp Panel",
    subtitle: process.env.APP_SUBTITLE || "Broker + Sale Person • Manual Send Only",
    dryRun: process.env.WA_DRY_RUN === "true"
  });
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
  const cc = (process.env.DEFAULT_COUNTRY_CODE || "91").replace(/\D/g, "");
  return digits.length === 10 && cc ? `${cc}${digits}` : digits;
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
    if (name && num) map[name.toLowerCase()] = cleanNumber(num);
  }
  return map;
}

function getTimezone() {
  return process.env.APP_TIMEZONE || "Asia/Kolkata";
}

function todayInTz() {
  return new Intl.DateTimeFormat("en-CA", { timeZone: getTimezone() }).format(new Date());
}

function calcOverdueDays(dueDateStr, fallbackOverdue) {
  if (dueDateStr) {
    const today = new Date(`${todayInTz()}T00:00:00Z`);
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
  const brand = process.env.APP_BRAND_NAME || "Account Reminder";
  const party = row.party_name || row.contact_name || "Customer";
  const stockId = row.stock_id || "-";
  const amount = formatINR(row.balance_rs);
  const overdue = calcOverdueDays(row.due_date, row.overdue_days);
  const tpl =
    process.env.WA_TEXT_TEMPLATE ||
    "{brand}: {party} (Stock {stockId}) balance Rs. {amount}, overdue {overdue} days.";
  return tpl
    .replace(/\{brand\}/g, brand)
    .replace(/\{party\}/g, party)
    .replace(/\{stockId\}/g, stockId)
    .replace(/\{amount\}/g, amount)
    .replace(/\{overdue\}/g, String(overdue));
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
  const langCode = process.env.WA_TEMPLATE_LANG || "en";
  const apiVer = process.env.WA_API_VERSION || "v21.0";

  if (!token || !phoneId) throw new Error("WA_CLOUD_TOKEN or WA_PHONE_NUMBER_ID missing");

  const party = row.party_name || row.contact_name || "Customer";
  const stockId = row.stock_id || "-";
  const amount = formatINR(row.balance_rs);
  const overdue = String(calcOverdueDays(row.due_date, row.overdue_days));

  const res = await fetch(`https://graph.facebook.com/${apiVer}/${phoneId}/messages`, {
    method: "POST",
    headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
    body: JSON.stringify({
      messaging_product: "whatsapp",
      to: number,
      type: "template",
      template: {
        name: template,
        language: { code: langCode },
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

  if (okCount === 0) throw new Error(errors.join(" | "));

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
          party, party, primaryNumber, dueDate,
          brokerName, brokerNo, salePerson, salePersonNo,
          balanceRs, overdueDays, stockId, entryKey,
          payStatus, msgStatus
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
  const from = String(req.query.from || "").trim();
  const to = String(req.query.to || "").trim();
  const params = [];
  const where = [];

  if (/^\d{4}-\d{2}-\d{2}$/.test(from)) {
    params.push(from);
    where.push(`due_date >= $${params.length}`);
  }
  if (/^\d{4}-\d{2}-\d{2}$/.test(to)) {
    params.push(to);
    where.push(`due_date <= $${params.length}`);
  }

  const sql = `
    SELECT * FROM reminders
    ${where.length ? `WHERE ${where.join(" AND ")}` : ""}
    ORDER BY due_date DESC, id DESC
  `;
  const { rows } = await pool.query(sql, params);
  res.json({ rows, timezone: getTimezone() });
});

app.get("/api/logs", requireAuth, async (req, res) => {
  const from = String(req.query.from || "").trim();
  const to = String(req.query.to || "").trim();
  const tz = getTimezone();
  const params = [tz];
  const where = [];

  if (/^\d{4}-\d{2}-\d{2}$/.test(from)) {
    params.push(from);
    where.push(`COALESCE(NULLIF(due_date, ''), TO_CHAR(created_at AT TIME ZONE $1, 'YYYY-MM-DD')) >= $${params.length}`);
  }
  if (/^\d{4}-\d{2}-\d{2}$/.test(to)) {
    params.push(to);
    where.push(`COALESCE(NULLIF(due_date, ''), TO_CHAR(created_at AT TIME ZONE $1, 'YYYY-MM-DD')) <= $${params.length}`);
  }

  const sql = `
    SELECT * FROM message_logs
    ${where.length ? `WHERE ${where.join(" AND ")}` : ""}
    ORDER BY created_at DESC, id DESC
    LIMIT 300
  `;
  const { rows } = await pool.query(sql, params);
  res.json({ rows, timezone: tz });
});

app.post("/api/reminders/:id/done", requireAuth, async (req, res) => {
  const { rows } = await pool.query("SELECT * FROM reminders WHERE id = $1", [req.params.id]);
  const row = rows[0];
  if (!row) return res.status(404).json({ error: "Not found" });

  const nextDone = row.payment_status === "done" ? "pending" : "done";
  const nextMsg = nextDone === "done" ? "stopped" : row.sent_at ? "sent" : "pending";

  await pool.query("UPDATE reminders SET payment_status = $1, msg_status = $2 WHERE id = $3", [
    nextDone, nextMsg, row.id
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
      err.message.slice(0, 300), row.id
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
        err.message.slice(0, 300), row.id
      ]);
    }
  }

  res.json({ ok: true, total: rows.length, sent, failed, error: errors.slice(0, 3).join(" | ") });
});

app.use(express.static("public"));

initDb()
  .then(() => app.listen(PORT, () => console.log(`Listening on ${PORT}`)))
  .catch((err) => {
    console.error("DB init failed:", err);
    process.exit(1);
  });
```[cite: 12]

---

### 3. `public/index.html`
```html
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>WhatsApp Reminder Panel</title>
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet" />
  <style>
    :root {
      --bg-grad: radial-gradient(circle at 12% 10%, rgba(16, 185, 129, 0.14), transparent 36%),
                radial-gradient(circle at 90% 14%, rgba(59, 130, 246, 0.14), transparent 38%),
                #f4f7fb;
      --card: rgba(255, 255, 255, 0.92);
      --text: #0f172a;
      --muted: #64748b;
      --border: #e2e8f0;
      --surface: #f8fafc;
      --row-hover: #f1f5f9;
      --primary: #10b981;
      --primary-soft: rgba(16, 185, 129, 0.14);
      --primary-text: #047857;
      --danger-soft: rgba(239, 68, 68, 0.14);
      --danger-text: #b91c1c;
      --blue: #2563eb;
      --blue-soft: rgba(37, 99, 235, 0.14);
      --blue-text: #1d4ed8;
      --shadow: 0 18px 40px -18px rgba(15, 23, 42, 0.18);
    }
    body.dark {
      --bg-grad: radial-gradient(circle at 12% 10%, rgba(16, 185, 129, 0.16), transparent 34%),
                radial-gradient(circle at 90% 14%, rgba(59, 130, 246, 0.16), transparent 36%),
                #090d16;
      --card: rgba(17, 24, 39, 0.92);
      --text: #f8fafc;
      --muted: #94a3b8;
      --border: #1f2937;
      --surface: #0f172a;
      --row-hover: #172033;
      --primary-soft: rgba(16, 185, 129, 0.2);
      --primary-text: #34d399;
      --danger-soft: rgba(239, 68, 68, 0.22);
      --danger-text: #f87171;
      --blue-soft: rgba(59, 130, 246, 0.22);
      --blue-text: #60a5fa;
      --shadow: 0 20px 45px -18px rgba(0, 0, 0, 0.65);
    }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
      background: var(--bg-grad); color: var(--text); min-height: 100vh; padding: 24px 16px;
    }
    .theme-btn {
      display: inline-flex; align-items: center; gap: 8px; padding: 9px 14px;
      border-radius: 999px; border: 1px solid var(--border); background: var(--surface);
      color: var(--text); font-size: 12px; font-weight: 700; cursor: pointer;
    }
    #loginBox { min-height: calc(100vh - 48px); display: flex; align-items: center; justify-content: center; }
    .login-theme-corner { position: fixed; top: 20px; right: 20px; }
    .login-card {
      background: var(--card); backdrop-filter: blur(12px); width: 100%; max-width: 420px;
      padding: 38px 34px; border-radius: 24px; box-shadow: var(--shadow);
      border: 1px solid var(--border); text-align: center;
    }
    .brand-icon {
      width: 62px; height: 62px; margin: 0 auto 18px; border-radius: 18px;
      background: linear-gradient(135deg, #10b981, #047857); color: #fff;
      display: flex; align-items: center; justify-content: center; font-size: 28px;
    }
    .login-card h2 { font-size: 24px; font-weight: 800; margin-bottom: 6px; }
    .login-card p { font-size: 13px; color: var(--muted); margin-bottom: 26px; }
    .input-group { text-align: left; margin-bottom: 16px; }
    .input-group label {
      display: block; font-size: 11px; font-weight: 700; color: var(--muted);
      margin-bottom: 6px; text-transform: uppercase; letter-spacing: 0.06em;
    }
    .input-group input {
      width: 100%; padding: 11px 14px; border: 1.5px solid var(--border);
      border-radius: 12px; font-size: 14px; background: var(--surface); color: var(--text); outline: none;
    }
    .btn-primary {
      width: 100%; padding: 13px 16px; border: none; border-radius: 12px;
      background: linear-gradient(135deg, #10b981, #059669); color: #fff;
      font-size: 14px; font-weight: 700; cursor: pointer;
    }
    #appBox { display: none; max-width: 1320px; margin: 0 auto; }
    .glass-card {
      background: var(--card); backdrop-filter: blur(12px); border: 1px solid var(--border);
      border-radius: 20px; box-shadow: var(--shadow); margin-bottom: 18px;
    }
    .topbar { padding: 18px 24px; display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 14px; }
    .topbar-left { display: flex; align-items: center; gap: 14px; }
    .topbar-icon {
      width: 46px; height: 46px; border-radius: 14px; background: var(--primary-soft);
      color: var(--primary-text); display: flex; align-items: center; justify-content: center; font-size: 22px;
    }
    .topbar h1 { font-size: 20px; font-weight: 800; }
    .topbar span { font-size: 12px; color: var(--muted); }
    .bulk-bar { padding: 16px 24px; display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 14px; }
    .stats-row { display: flex; flex-wrap: wrap; gap: 10px; }
    .stat-pill {
      padding: 7px 12px; border-radius: 12px; background: var(--surface);
      border: 1px solid var(--border); font-size: 12px; font-weight: 600; color: var(--muted);
    }
    .stat-pill strong { color: var(--text); margin-left: 4px; }
    .bulk-actions { display: flex; flex-wrap: wrap; align-items: center; gap: 10px; }
    .btn-bulk { padding: 10px 15px; border-radius: 12px; border: 1px solid transparent; font-size: 13px; font-weight: 700; cursor: pointer; }
    .btn-bulk:disabled { opacity: 0.5; cursor: not-allowed; }
    .btn-bulk-off { background: var(--danger-soft); color: var(--danger-text); border-color: rgba(239,68,68,0.28); }
    .btn-bulk-on { background: var(--primary-soft); color: var(--primary-text); border-color: rgba(16,185,129,0.28); }
    .btn-bulk-send { background: linear-gradient(135deg, #2563eb, #1d4ed8); color: #fff; }
    .upload-card { padding: 20px 24px; }
    .upload-card h3 { font-size: 15px; font-weight: 700; margin-bottom: 4px; }
    .upload-sub { font-size: 12px; color: var(--muted); margin-bottom: 14px; }
    .upload-zone {
      display: flex; flex-wrap: wrap; align-items: center; gap: 12px;
      padding: 16px; border: 2px dashed var(--border); border-radius: 14px; background: var(--surface);
    }
    .upload-zone input[type="file"] { flex: 1; min-width: 220px; font-size: 13px; color: var(--muted); }
    .upload-zone button { padding: 10px 22px; border: none; border-radius: 11px; background: var(--blue); color: #fff; font-size: 13px; font-weight: 700; cursor: pointer; }
    #msg { margin-top: 10px; font-size: 13px; font-weight: 600; }
    .filter-bar { padding: 16px 24px; display: flex; flex-wrap: wrap; align-items: flex-end; justify-content: space-between; gap: 12px; }
    .filter-left { display: flex; flex-wrap: wrap; align-items: flex-end; gap: 10px; }
    .tab-group { display: flex; gap: 8px; }
    .table-card { overflow: hidden; }
    .table-wrap { overflow-x: auto; }
    table { width: 100%; border-collapse: collapse; min-width: 1000px; }
    thead th {
      background: var(--surface); color: var(--muted); font-size: 11px; font-weight: 800;
      text-transform: uppercase; letter-spacing: 0.05em; padding: 13px 15px; text-align: left; border-bottom: 1px solid var(--border);
    }
    tbody td { padding: 13px 15px; font-size: 13px; border-bottom: 1px solid var(--border); vertical-align: middle; }
    tbody tr:hover { background: var(--row-hover); }
    .name-cell { font-weight: 700; }
    .sub-text { display: block; font-size: 11px; color: var(--muted); margin-top: 2px; }
    .mono { font-variant-numeric: tabular-nums; }
    .badge { display: inline-block; padding: 4px 10px; border-radius: 999px; font-size: 11px; font-weight: 700; text-transform: capitalize; }
    .badge-green { background: var(--primary-soft); color: var(--primary-text); }
    .badge-red { background: var(--danger-soft); color: var(--danger-text); }
    .badge-blue { background: var(--blue-soft); color: var(--blue-text); }
    .badge-gray { background: var(--surface); color: var(--muted); border: 1px solid var(--border); }
    .err-text { display: block; font-size: 11px; color: var(--danger-text); margin-top: 3px; max-width: 220px; word-break: break-word; }
    .actions { display: flex; flex-wrap: wrap; gap: 6px; }
    .btn-sm { padding: 6px 10px; border-radius: 9px; font-size: 12px; font-weight: 700; border: 1px solid transparent; cursor: pointer; }
    .btn-sm:disabled { opacity: 0.45; cursor: not-allowed; }
    .btn-done { background: var(--surface); color: var(--text); border-color: var(--border); }
    .btn-auto-on { background: var(--danger-soft); color: var(--danger-text); }
    .btn-auto-off { background: var(--primary-soft); color: var(--primary-text); }
    .btn-send { background: var(--blue); color: #fff; }
    .empty-state { text-align: center; padding: 40px 16px; color: var(--muted); }
  </style>
</head>
<body>
  <div id="loginBox">
    <button class="theme-btn login-theme-corner" onclick="toggleTheme()" id="loginThemeBtn"></button>
    <div class="login-card">
      <div class="brand-icon">&#128172;</div>
      <h2 id="loginTitle"></h2>
      <p id="loginSub"></p>
      <form onsubmit="event.preventDefault(); login();">
        <div class="input-group">
          <label for="pw">Password</label>
          <input id="pw" type="password" required />
        </div>
        <button id="loginBtn" type="submit" class="btn-primary"></button>
      </form>
    </div>
  </div>

  <div id="appBox">
    <div class="glass-card topbar">
      <div class="topbar-left">
        <div class="topbar-icon">&#128172;</div>
        <div>
          <h1 id="appTitle"></h1>
          <span id="appSub"></span>
        </div>
      </div>
      <button class="theme-btn" onclick="toggleTheme()" id="appThemeBtn"></button>
    </div>

    <div class="glass-card bulk-bar">
      <div class="stats-row">
        <div class="stat-pill">Total <strong id="statTotal">0</strong></div>
        <div class="stat-pill">Auto ON <strong id="statAutoOn">0</strong></div>
        <div class="stat-pill">Pending / Failed <strong id="statReady">0</strong></div>
        <div class="stat-pill">Sent <strong id="statSent">0</strong></div>
      </div>
      <div class="bulk-actions">
        <button class="btn-bulk btn-bulk-off" id="bulkOffBtn" onclick="bulkToggle(false)"></button>
        <button class="btn-bulk btn-bulk-on" id="bulkOnBtn" onclick="bulkToggle(true)"></button>
        <button class="btn-bulk btn-bulk-send" id="sendAllBtn" onclick="sendAllNow()"></button>
      </div>
    </div>

    <div class="glass-card upload-card">
      <h3 id="uploadTitle"></h3>
      <p class="upload-sub" id="uploadSub"></p>
      <form id="upForm" class="upload-zone">
        <input type="file" name="excelFile" accept=".xlsx,.xls,.csv" required />
        <button id="uploadBtn" type="submit"></button>
      </form>
      <p id="msg"></p>
    </div>

    <div class="glass-card filter-bar">
      <div class="filter-left">
        <div class="input-group" style="margin:0;">
          <label for="fromDate">From</label>
          <input id="fromDate" type="date" />
        </div>
        <div class="input-group" style="margin:0;">
          <label for="toDate">To</label>
          <input id="toDate" type="date" />
        </div>
        <button class="btn-bulk btn-bulk-send" id="getDataBtn" onclick="getActiveData()"></button>
        <button class="btn-sm btn-done" style="padding:10px 14px;" id="allDataBtn" onclick="loadAllData()"></button>
      </div>
      <div class="tab-group">
        <button class="btn-sm btn-send" id="tabRemindersBtn" onclick="switchTab('reminders')"></button>
        <button class="btn-sm btn-done" id="tabLogsBtn" onclick="switchTab('logs')"></button>
      </div>
    </div>

    <div class="glass-card table-card" id="remindersCard">
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Party / Stock</th><th>Broker</th><th>Sale Person</th><th>Balance</th>
              <th>Due Date</th><th>Auto</th><th>Message</th><th>Actions</th>
            </tr>
          </thead>
          <tbody id="rows"></tbody>
        </table>
      </div>
    </div>

    <div class="glass-card table-card" id="logsCard" style="display:none;">
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Time</th><th>Party / Stock</th><th>Role</th><th>Number</th>
              <th>Balance</th><th>Mode</th><th>Status</th><th>Error</th>
            </tr>
          </thead>
          <tbody id="logRows"></tbody>
        </table>
      </div>
    </div>
  </div>

  <script>
    const UI = {
      loginTitle: "Sign In",
      loginSub: "Reminder Control Panel",
      signIn: "Sign In",
      uploadTitle: "Upload Sheet (.xls / .xlsx / .csv)",
      uploadSub: "Party, Broker / Broker No, Sale Person / Sale Person No, Balance(Rs), Due Dt, Stock Id",
      uploadBtn: "Upload",
      getData: "Get Data",
      allData: "All Records",
      tabReminders: "Reminders",
      tabLogs: "Logs",
      bulkOff: "All Auto OFF",
      bulkOn: "All Auto ON",
      sendAll: "Send All",
      dark: "Dark Mode",
      light: "Light Mode",
      prompt: "Select dates and click Get Data (or All Records)."
    };

    let activeTab = "reminders";
    let activeTz = undefined;

    function setLabels() {
      document.getElementById("loginTitle").textContent = UI.loginTitle;
      document.getElementById("loginSub").textContent = UI.loginSub;
      document.getElementById("loginBtn").textContent = UI.signIn;
      document.getElementById("uploadTitle").textContent = UI.uploadTitle;
      document.getElementById("uploadSub").textContent = UI.uploadSub;
      document.getElementById("uploadBtn").textContent = UI.uploadBtn;
      document.getElementById("getDataBtn").textContent = UI.getData;
      document.getElementById("allDataBtn").textContent = UI.allData;
      document.getElementById("tabRemindersBtn").textContent = UI.tabReminders;
      document.getElementById("tabLogsBtn").textContent = UI.tabLogs;
      document.getElementById("bulkOffBtn").textContent = UI.bulkOff;
      document.getElementById("bulkOnBtn").textContent = UI.bulkOn;
      document.getElementById("sendAllBtn").textContent = UI.sendAll;
      document.getElementById("rows").innerHTML = `<tr><td colspan="8" class="empty-state">${UI.prompt}</td></tr>`;
      document.getElementById("logRows").innerHTML = `<tr><td colspan="8" class="empty-state">${UI.prompt}</td></tr>`;
    }

    function applyTheme(theme) {
      const isDark = theme === "dark";
      document.body.classList.toggle("dark", isDark);
      const label = isDark ? UI.light : UI.dark;
      ["loginThemeBtn", "appThemeBtn"].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.textContent = label;
      });
      localStorage.setItem("due_theme", theme);
    }

    function toggleTheme() {
      applyTheme(document.body.classList.contains("dark") ? "light" : "dark");
    }

    setLabels();
    applyTheme(localStorage.getItem("due_theme") || "light");

    function escapeHtml(val) {
      return String(val ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;");
    }

    function formatAmount(num) {
      return Number(num || 0).toLocaleString(undefined, { maximumFractionDigits: 0 });
    }

    function msgBadge(status) {
      if (status === "sent" || status === "dry_run") return `<span class="badge badge-green">${escapeHtml(status)}</span>`;
      if (status === "failed") return '<span class="badge badge-red">failed</span>';
      if (status === "stopped") return '<span class="badge badge-gray">stopped</span>';
      return '<span class="badge badge-blue">pending</span>';
    }

    function getDateQuery() {
      const from = document.getElementById("fromDate").value;
      const to = document.getElementById("toDate").value;
      const qs = new URLSearchParams();
      if (from) qs.set("from", from);
      if (to) qs.set("to", to);
      const s = qs.toString();
      return s ? `?${s}` : "";
    }

    function switchTab(tab) {
      activeTab = tab;
      document.getElementById("remindersCard").style.display = tab === "reminders" ? "block" : "none";
      document.getElementById("logsCard").style.display = tab === "logs" ? "block" : "none";
      document.getElementById("tabRemindersBtn").className = `btn-sm ${tab === "reminders" ? "btn-send" : "btn-done"}`;
      document.getElementById("tabLogsBtn").className = `btn-sm ${tab === "logs" ? "btn-send" : "btn-done"}`;
      getActiveData();
    }

    function loadAllData() {
      document.getElementById("fromDate").value = "";
      document.getElementById("toDate").value = "";
      getActiveData();
    }

    async function getActiveData() {
      if (activeTab === "logs") await loadLogs();
      else await loadRows();
    }

    function updateStats(rows) {
      document.getElementById("statTotal").textContent = rows.length;
      document.getElementById("statAutoOn").textContent = rows.filter(r => Boolean(r.auto_send)).length;
      document.getElementById("statReady").textContent = rows.filter(r => r.payment_status !== "done" && r.auto_send && ["pending", "failed"].includes(r.msg_status)).length;
      document.getElementById("statSent").textContent = rows.filter(r => r.msg_status === "sent").length;
    }

    async function loadConfig() {
      const r = await fetch("/api/config");
      if (!r.ok) return;
      const cfg = await r.json();
      document.title = cfg.brandName;
      document.getElementById("appTitle").textContent = cfg.brandName;
      document.getElementById("appSub").textContent = cfg.subtitle;
    }

    async function login() {
      const btn = document.getElementById("loginBtn");
      btn.disabled = true;
      try {
        const r = await fetch("/api/login", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ password: document.getElementById("pw").value })
        });
        if (!r.ok) return alert("Invalid password");
        document.getElementById("loginBox").style.display = "none";
        document.getElementById("appBox").style.display = "block";
        await loadConfig();
      } finally { btn.disabled = false; }
    }

    async function loadRows() {
      const r = await fetch("/api/reminders" + getDateQuery());
      if (r.status === 401) {
        document.getElementById("appBox").style.display = "none";
        document.getElementById("loginBox").style.display = "flex";
        return;
      }
      const data = await r.json();
      activeTz = data.timezone || activeTz;
      const rows = data.rows || [];
      updateStats(rows);
      const tbody = document.getElementById("rows");
      if (!rows.length) {
        tbody.innerHTML = '<tr><td colspan="8" class="empty-state">No records.</td></tr>';
        return;
      }
      tbody.innerHTML = rows.map(x => {
        const id = Number(x.id);
        const isDone = x.payment_status === "done";
        const autoOn = Boolean(x.auto_send);
        return `
          <tr>
            <td><span class="name-cell">${escapeHtml(x.party_name || x.contact_name)}</span><span class="sub-text">${escapeHtml(x.stock_id || "-")}</span></td>
            <td>${x.broker_name ? escapeHtml(x.broker_name) : '<span class="sub-text">-</span>'}${x.broker_no ? '<span class="sub-text mono">' + escapeHtml(x.broker_no) + '</span>' : ""}</td>
            <td>${x.sale_person ? escapeHtml(x.sale_person) : "-"}${x.sale_person_no ? '<span class="sub-text mono">' + escapeHtml(x.sale_person_no) + '</span>' : ""}</td>
            <td class="mono"><strong>${formatAmount(x.balance_rs)}</strong></td>
            <td class="mono">${escapeHtml(x.due_date)}</td>
            <td>${autoOn ? '<span class="badge badge-green">ON</span>' : '<span class="badge badge-gray">OFF</span>'}</td>
            <td>${msgBadge(x.msg_status)}${x.error_msg ? '<span class="err-text">' + escapeHtml(x.error_msg) + '</span>' : ""}</td>
            <td><div class="actions">
              <button class="btn-sm btn-done" onclick="toggleDone(${id}, this)">${isDone ? "Pending" : "Done"}</button>
              <button class="btn-sm ${autoOn ? "btn-auto-on" : "btn-auto-off"}" onclick="toggleAuto(${id}, this)">${autoOn ? "OFF" : "ON"}</button>
              <button class="btn-sm btn-send" onclick="sendNow(${id}, this)" ${isDone ? "disabled" : ""}>Send</button>
            </div></td>
          </tr>`;
      }).join("");
    }

    async function loadLogs() {
      const r = await fetch("/api/logs" + getDateQuery());
      if (r.status === 401) {
        document.getElementById("appBox").style.display = "none";
        document.getElementById("loginBox").style.display = "flex";
        return;
      }
      const data = await r.json();
      activeTz = data.timezone || activeTz;
      const rows = data.rows || [];
      const tbody = document.getElementById("logRows");
      if (!rows.length) {
        tbody.innerHTML = '<tr><td colspan="8" class="empty-state">No logs.</td></tr>';
        return;
      }
      tbody.innerHTML = rows.map(x => `
        <tr>
          <td class="mono">${escapeHtml(new Date(x.created_at).toLocaleString(undefined, activeTz ? { timeZone: activeTz } : {}))}</td>
          <td><span class="name-cell">${escapeHtml(x.party_name || "-")}</span><span class="sub-text">${escapeHtml(x.stock_id || "-")}</span></td>
          <td>${escapeHtml(x.recipient_role)}</td>
          <td class="mono">${escapeHtml(x.recipient_number)}</td>
          <td class="mono">${formatAmount(x.balance_rs)}</td>
          <td>${escapeHtml(x.send_mode)}</td>
          <td>${msgBadge(x.status)}</td>
          <td>${x.error_msg ? '<span class="err-text">' + escapeHtml(x.error_msg) + '</span>' : "-"}</td>
        </tr>`).join("");
    }

    async function toggleDone(id, btn) {
      btn.disabled = true;
      try { const r = await fetch(`/api/reminders/${id}/done`, { method: "POST" }); if (r.ok) await loadRows(); }
      finally { btn.disabled = false; }
    }

    async function toggleAuto(id, btn) {
      btn.disabled = true;
      try { const r = await fetch(`/api/reminders/${id}/toggle`, { method: "POST" }); if (r.ok) await loadRows(); }
      finally { btn.disabled = false; }
    }

    async function bulkToggle(autoSend) {
      const offBtn = document.getElementById("bulkOffBtn");
      const onBtn = document.getElementById("bulkOnBtn");
      offBtn.disabled = true; onBtn.disabled = true;
      try {
        const r = await fetch("/api/reminders/bulk-toggle", {
          method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ auto_send: autoSend })
        });
        const d = await r.json().catch(() => ({}));
        if (!r.ok) return alert(d.error || "Failed");
        await loadRows();
      } finally { offBtn.disabled = false; onBtn.disabled = false; }
    }

    async function sendNow(id, btn) {
      btn.disabled = true;
      try {
        const r = await fetch(`/api/reminders/${id}/send`, { method: "POST" });
        const d = await r.json().catch(() => ({}));
        alert(d.ok ? "Sent" : (d.error || "Failed"));
        await loadRows();
      } finally { btn.disabled = false; }
    }

    async function sendAllNow() {
      if (!confirm("Send to all eligible rows?")) return;
      const btn = document.getElementById("sendAllBtn");
      const orig = btn.textContent;
      btn.disabled = true; btn.textContent = "...";
      try {
        const r = await fetch("/api/reminders/send-all", { method: "POST" });
        const d = await r.json().catch(() => ({}));
        if (!r.ok) return alert(d.error || "Failed");
        alert(`${d.sent} sent, ${d.failed} failed / ${d.total}`);
        await getActiveData();
      } finally { btn.disabled = false; btn.textContent = orig; }
    }

    document.getElementById("upForm").addEventListener("submit", async (e) => {
      e.preventDefault();
      const btn = document.getElementById("uploadBtn");
      const msgEl = document.getElementById("msg");
      btn.disabled = true;
      try {
        const r = await fetch("/api/upload", { method: "POST", body: new FormData(e.target) });
        const d = await r.json().catch(() => ({}));
        if (d.ok) { msgEl.style.color = "var(--primary-text)"; msgEl.textContent = `Imported ${d.count}`; e.target.reset(); }
        else { msgEl.style.color = "var(--danger-text)"; msgEl.textContent = d.error || "Failed"; }
        await getActiveData();
      } finally { btn.disabled = false; }
    });
  </script>
</body>
</html>
```[cite: 13]
