const fs = require("fs");
const express = require("express");
const session = require("express-session");
const multer = require("multer");
const XLSX = require("xlsx");
const cron = require("node-cron");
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

function isSundayIST() {
  const weekday = new Intl.DateTimeFormat("en-US", {
    timeZone: "Asia/Kolkata",
    weekday: "short"
  }).format(new Date());
  return weekday === "Sun";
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

function buildReminderText(row) {
  const party = row.party_name || row.contact_name || "Customer";
  const stockId = row.stock_id || "-";
  const amount = formatINR(row.balance_rs);
  const overdue = calcOverdueDays(row.due_date, row.overdue_days);
  return `TANTEJ DIAMOND ACCOUNT: ${party} na Stock Id ${stockId} nu Rs. ${amount} baki che, ${overdue} divas overdue che. Aaje payment clear kari aapjo.`;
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

async function deliverReminderRow(row) {
  const recipients = getRecipients(row);
  if (recipients.length === 0) {
    throw new Error("Neither Broker No nor Sale Person No found");
  }

  const errors = [];
  for (const rec of recipients) {
    try {
      await sendWhatsAppMessage({ number: rec.number, row });
    } catch (err) {
      errors.push(`${rec.role} (${rec.number}): ${err.message}`);
    }
  }

  if (errors.length === recipients.length) {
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

      await client.query(
        `
        INSERT INTO reminders (
          contact_name, party_name, number, due_date,
          broker_name, broker_no, sale_person, sale_person_no,
          balance_rs, overdue_days, stock_id,
          payment_status, msg_status, auto_send
        )
        VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13,TRUE)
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

// Bulk ON/OFF for all reminders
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
    await deliverReminderRow(row);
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

// Bulk Send Now for all eligible rows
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
      await deliverReminderRow(row);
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

cron.schedule(
  "0 9 * * *",
  async () => {
    if (isSundayIST()) {
      console.log("[CRON] Skipping auto-send on Sunday (IST)");
      return;
    }

    const today = todayIST();
    const { rows } = await pool.query(
      `
      SELECT * FROM reminders
      WHERE payment_status != 'done'
        AND auto_send = TRUE
        AND msg_status = 'pending'
        AND due_date <= $1
      ORDER BY id ASC
      `,
      [today]
    );

    for (const row of rows) {
      try {
        await deliverReminderRow(row);
      } catch (err) {
        await pool.query("UPDATE reminders SET msg_status = 'failed', error_msg = $1 WHERE id = $2", [
          err.message.slice(0, 300),
          row.id
        ]);
      }
    }
  },
  { timezone: "Asia/Kolkata" }
);

app.use(express.static("public"));

initDb()
  .then(() => app.listen(PORT, () => console.log(`Listening on ${PORT}`)))
  .catch((err) => {
    console.error("DB init failed:", err);
    process.exit(1);
  });