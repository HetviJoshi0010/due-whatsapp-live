// server.js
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

if (process.env.NODE_ENV === "production") {
  app.set("trust proxy", 1);
}

app.use(express.json());
app.use(
  session({
    name: "due_sid",
    secret: process.env.SESSION_SECRET || "change-session-secret",
    resave: false,
    saveUninitialized: false,
    rolling: true,
    cookie: {
      httpOnly: true,
      sameSite: "lax",
      secure: process.env.COOKIE_SECURE === "true",
      maxAge: 90 * 60 * 1000 // 1 hour 30 minutes (in ms)
    }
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

app.get("/api/session", (req, res) => {
  res.json({ authed: Boolean(req.session?.authed) });
});

app.get("/api/config", requireAuth, (req, res) => {
  res.json({
    brandName: process.env.APP_BRAND_NAME || "Tantej Diamonds",
    subtitle: process.env.APP_SUBTITLE || "Due Date WhatsApp Panel • Broker + Sale Person",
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
  const brand = process.env.APP_BRAND_NAME || "Tantej Diamonds";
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
  try {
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
  } catch (logErr) {
    console.error("Failed to insert message_logs:", logErr);
  }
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
  const fallbackNo = cleanNumber(row.number);

  if (brokerNo) list.push({ role: "Broker", name: row.broker_name || "Broker", number: brokerNo });
  if (salePersonNo) list.push({ role: "Sale Person", name: row.sale_person || "Sale Person", number: salePersonNo });
  if (!brokerNo && !salePersonNo && fallbackNo) {
    list.push({ role: "Party / Fallback", name: row.party_name || row.contact_name || "Customer", number: fallbackNo });
  }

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

  const finalStatus = process.env.WA_DRY_RUN === "true" ? "dry_run" : "sent";
  await pool.query(
    "UPDATE reminders SET msg_status = $1, error_msg = $2, sent_at = NOW() WHERE id = $3",
    [finalStatus, errors.length ? errors.join(" | ").slice(0, 300) : null, row.id]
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
            WHEN reminders.msg_status IN ('sent', 'dry_run') AND ABS(COALESCE(reminders.balance_rs, 0) - EXCLUDED.balance_rs) < 0.01 THEN reminders.msg_status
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
  const showAll = String(req.query.all || "") === "true";
  const params = [];
  const where = [];

  if (!showAll && /^\d{4}-\d{2}-\d{2}$/.test(from)) {
    params.push(from);
    where.push(`due_date >= $${params.length}`);
  }
  if (!showAll && /^\d{4}-\d{2}-\d{2}$/.test(to)) {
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
  const showAll = String(req.query.all || "") === "true";
  const tz = getTimezone();
  const params = [tz];
  const where = [];

  if (!showAll && /^\d{4}-\d{2}-\d{2}$/.test(from)) {
    params.push(from);
    where.push(`TO_CHAR(created_at AT TIME ZONE $1, 'YYYY-MM-DD') >= $${params.length}`);
  }
  if (!showAll && /^\d{4}-\d{2}-\d{2}$/.test(to)) {
    params.push(to);
    where.push(`TO_CHAR(created_at AT TIME ZONE $1, 'YYYY-MM-DD') <= $${params.length}`);
  }

  const sql = `
    SELECT * FROM message_logs
    ${where.length ? `WHERE ${where.join(" AND ")}` : ""}
    ORDER BY created_at DESC, id DESC
    LIMIT 1000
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

app.delete("/api/reminders/cleanup", requireAuth, async (req, res) => {
  const before = String(req.query.before || "").trim();
  const includeLogs = String(req.query.logs || "") === "true";
  if (!/^\d{4}-\d{2}-\d{2}$/.test(before)) {
    return res.status(400).json({ error: "before=YYYY-MM-DD required" });
  }

  const rRes = await pool.query("DELETE FROM reminders WHERE due_date < $1", [before]);
  let lCount = 0;
  if (includeLogs) {
    const lRes = await pool.query(
      "DELETE FROM message_logs WHERE (created_at AT TIME ZONE $1)::date < $2::date",
      [getTimezone(), before]
    );
    lCount = lRes.rowCount;
  }
  res.json({ ok: true, deletedReminders: rRes.rowCount, deletedLogs: lCount });
});

app.delete("/api/reminders/:id", requireAuth, async (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) {
    return res.status(400).json({ error: "Invalid id" });
  }
  const result = await pool.query("DELETE FROM reminders WHERE id = $1 RETURNING id", [id]);
  if (!result.rowCount) return res.status(404).json({ error: "Not found" });
  res.json({ ok: true, deletedId: id });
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
