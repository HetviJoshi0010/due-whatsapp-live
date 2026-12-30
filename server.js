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
  if (typeof val === "number") {
    const d = XLSX.SSF.parse_date_code(val);
    if (d?.y && d?.m && d?.d) {
      return `${String(d.y).padStart(4, "0")}-${String(d.m).padStart(2, "0")}-${String(d.d).padStart(2, "0")}`;
    }
  }
  const m = String(val).trim().match(/^(\d{2})[-/](\d{2})[-/](\d{4})$/);
  if (m) return `${m[3]}-${m[2]}-${m[1]}`;
  const iso = String(val).trim().slice(0, 10);
  return /^\d{4}-\d{2}-\d{2}$/.test(iso) ? iso : "";
}

function cleanNumber(raw) {
  const digits = String(raw || "").replace(/\D/g, "");
  return digits.length === 10 ? `91${digits}` : digits;
}

function isDonePayment(raw) {
  return ["paid", "done", "received", "clear", "cleared"].includes(
    String(raw || "").trim().toLowerCase()
  );
}

async function sendWhatsAppTemplate({ number, contactName, dueDate }) {
  if (process.env.WA_DRY_RUN === "true") {
    console.log(`[DRY RUN] WhatsApp template skipped for ${number} (${contactName}, ${dueDate})`);
    return;
  }

  const token = process.env.WA_CLOUD_TOKEN;
  const phoneId = process.env.WA_PHONE_NUMBER_ID;
  const template = process.env.WA_TEMPLATE_NAME || "due_date_reminder";

  if (!token || !phoneId) throw new Error("WA_CLOUD_TOKEN or WA_PHONE_NUMBER_ID missing");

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
              { type: "text", text: contactName },
              { type: "text", text: dueDate }
            ]
          }
        ]
      }
    })
  });

  if (!res.ok) throw new Error(`WA ${res.status}: ${await res.text()}`);
}

async function deliverReminderRow(row) {
  await sendWhatsAppTemplate({
    number: row.number,
    contactName: row.contact_name,
    dueDate: row.due_date
  });
  await pool.query(
    "UPDATE reminders SET msg_status = 'sent', error_msg = NULL, sent_at = NOW() WHERE id = $1",
    [row.id]
  );
}

app.post("/api/upload", requireAuth, upload.single("excelFile"), async (req, res) => {
  const client = await pool.connect();
  try {
    if (!req.file) return res.status(400).json({ error: "Excel file required" });
    const wb = XLSX.readFile(req.file.path);
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
    fs.unlinkSync(req.file.path);

    let count = 0;
    await client.query("BEGIN");

    for (const r of rows) {
      const lower = Object.fromEntries(Object.entries(r).map(([k, v]) => [k.trim().toLowerCase(), v]));
      const name = String(lower["contact name"] || lower.contactname || lower.name || "").trim() || "Customer";
      const number = cleanNumber(lower.number || lower.phone || "");
      const dueDate = normalizeDate(lower["due date"] || lower.duedate || "");
      if (!number || !dueDate) continue;

      const done = isDonePayment(lower["payment status"] || lower.payment || lower.status || "");
      const payStatus = done ? "done" : "pending";
      const msgStatus = done ? "stopped" : "pending";

      await client.query(
        `
        INSERT INTO reminders (contact_name, number, due_date, payment_status, msg_status, auto_send)
        VALUES ($1, $2, $3, $4, $5, TRUE)
        ON CONFLICT (number, due_date) DO UPDATE SET
          contact_name = EXCLUDED.contact_name,
          payment_status = EXCLUDED.payment_status,
          msg_status = CASE
            WHEN EXCLUDED.payment_status = 'done' THEN 'stopped'
            WHEN reminders.msg_status = 'sent' THEN 'sent'
            ELSE 'pending'
          END
        `,
        [name, number, dueDate, payStatus, msgStatus]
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
