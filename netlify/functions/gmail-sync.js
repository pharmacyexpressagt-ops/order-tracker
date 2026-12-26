/* Hourly Gmail report sync (Netlify Scheduled Function).
   Reads the latest eNfinity delivery + pickup report attachments from the
   pharmacy Gmail, matches them to open orders in Firebase and updates bill no,
   amount, payment, status and (when not manually changed) the order date.
   Manual run: /.netlify/functions/gmail-sync?key=SYNC_SECRET */
const admin = require("firebase-admin");
const XLSX = require("xlsx");

exports.config = { schedule: "@hourly" };

const PAYMAP = { Cash: "cash", UPI: "upi", Credit: "credit", Card: "card", Online: "online", "RTGS/NEFT": "rtgs" };
const SENDER = "enfinity-reports-alerts@evital.in";
const REPORTS = [
  { kind: "delivery", query: `from:${SENDER} has:attachment newer_than:3d subject:"Automation Export (delivery)"` },
  { kind: "pickup", query: `from:${SENDER} has:attachment newer_than:3d subject:"PEX AUTOMATION(PICKUP)"` },
];

const cleanPhone = p => String(p || "").replace(/[^\d]/g, "").replace(/^91(?=\d{10}$)/, "").replace(/^0(?=\d{10}$)/, "");
const netOf = o => (o.invoice ? Math.max(0, (+o.invoice.amount || 0) - (+o.invoice.returnAmount || 0)) : (+o.amount || 0));
const reportDay = s => { const m = /^(\d{2})\/(\d{2})\/(\d{4})/.exec(String(s || "")); return m ? `${m[3]}-${m[2]}-${m[1]}` : ""; };
const istToday = () => new Intl.DateTimeFormat("en-CA", { timeZone: "Asia/Kolkata", year: "numeric", month: "2-digit", day: "2-digit" }).format(new Date());
const addDays = (s, n) => { const d = new Date(s + "T00:00:00Z"); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); };

let app;
function db() {
  if (!app) {
    const sa = JSON.parse(process.env.FIREBASE_SERVICE_ACCOUNT);
    app = admin.initializeApp({ credential: admin.credential.cert(sa), databaseURL: process.env.FIREBASE_DB_URL });
  }
  return admin.database();
}

async function gmailToken() {
  const body = new URLSearchParams({
    client_id: process.env.GMAIL_CLIENT_ID,
    client_secret: process.env.GMAIL_CLIENT_SECRET,
    refresh_token: process.env.GMAIL_REFRESH_TOKEN,
    grant_type: "refresh_token",
  });
  const r = await fetch("https://oauth2.googleapis.com/token", { method: "POST", body });
  const j = await r.json();
  if (!r.ok) throw new Error("Gmail token: " + (j.error_description || j.error || r.status));
  return j.access_token;
}

async function gget(token, path) {
  const r = await fetch("https://gmail.googleapis.com/gmail/v1/users/me/" + path, { headers: { Authorization: "Bearer " + token } });
  const j = await r.json();
  if (!r.ok) throw new Error("Gmail " + path + ": " + (j.error?.message || r.status));
  return j;
}

function findXlsx(part) {
  if (!part) return null;
  if (part.filename && /\.xlsx?$/i.test(part.filename) && part.body && part.body.attachmentId) return part;
  for (const p of part.parts || []) { const f = findXlsx(p); if (f) return f; }
  return null;
}

// Latest report attachment for one kind -> array of row objects
async function latestRows(token, query) {
  const list = await gget(token, "messages?maxResults=5&q=" + encodeURIComponent(query));
  if (!list.messages || !list.messages.length) return null;
  const msg = await gget(token, "messages/" + list.messages[0].id + "?format=full");
  const part = findXlsx(msg.payload);
  if (!part) return null;
  const att = await gget(token, `messages/${msg.id}/attachments/${part.body.attachmentId}`);
  const buf = Buffer.from(att.data.replace(/-/g, "+").replace(/_/g, "/"), "base64");
  const wb = XLSX.read(buf, { type: "buffer" });
  const grid = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: "" });
  const head = grid[0].map(h => String(h).trim().toLowerCase());
  const col = (names, fallback) => { const i = head.findIndex(h => names.includes(h)); return i >= 0 ? i : fallback; };
  const c = {
    st: col(["order status"], 0), bill: col(["bill no"], 1), mob: col(["mobile no.", "mobile no"], 2),
    pay: col(["payment method"], 3), dt: col(["sale datetime"], 4), cust: col(["customers / organization", "customers/organization"], 5),
    amt: col(["total net sales amount"], 6),
  };
  return grid.slice(1).filter(r => r[c.bill] !== "" || r[c.mob] !== "").map(r => ({
    status: String(r[c.st]).trim(), bill: String(r[c.bill]).trim(), mobile: String(r[c.mob]), pay: String(r[c.pay]).trim(),
    dt: String(r[c.dt]), amount: Number(r[c.amt]) || 0,
  }));
}

async function runSync(by = "Gmail sync") {
  const out = { matched: 0, billed: 0, delivered: 0, dateMoved: 0, dateKept: 0, draftSkipped: 0, notFound: 0, reports: {} };
  const token = await gmailToken();
  const today = istToday();
  const snap = await db().ref("orders").orderByChild("day").startAt(addDays(today, -30)).endAt(addDays(today, 2)).get();
  const all = [];
  snap.forEach(c => { const o = { ...c.val(), id: c.key }; if (!o.clearedAt) all.push(o); });
  const used = new Set();
  const updates = {};

  for (const rep of REPORTS) {
    const rows = await latestRows(token, rep.query);
    out.reports[rep.kind] = rows ? rows.length : 0;
    if (!rows) continue;
    const want = rep.kind;
    const pool = all.filter(o => !o.sentAt && o.type === want);
    for (const r of rows) {
      const phone = cleanPhone(r.mobile), amount = r.amount;
      const o = pool.find(x => !used.has(x.id) && x.phone === phone && Math.abs(netOf(x) - amount) < 1);
      if (!o) { out.notFound++; continue; }
      used.add(o.id); out.matched++;
      if (r.status !== "completed") { out.draftSkipped++; continue; }
      const base = o.invoice || { completeDraftBy: by, checkedBy: o.recheckBy || "", deliveryBoy: "", deliveryStatus: "pending", paymentMethod: "", returnAmount: 0, remark: "", at: Date.now(), by };
      const inv = { ...base, billNo: r.bill, amount, paymentMethod: PAYMAP[r.pay] || base.paymentMethod || "" };
      if (r.bill !== base.billNo) out.billed++;
      if (!o.invoice || ["pending", "assigned"].includes(base.deliveryStatus)) {
        const ns = want === "pickup" ? "pickup" : "delivered";
        inv.deliveryStatus = ns; if (base.deliveryStatus !== ns) out.delivered++;
      }
      const base2 = `orders/${o.id}`;
      updates[base2 + "/invoice"] = inv;
      const d = reportDay(r.dt);
      if (d && d !== o.day) {
        if (o.dayManual) out.dateKept++;
        else { updates[base2 + "/day"] = d; updates[base2 + "/transferredFrom"] = o.day; out.dateMoved++; }
      }
      updates[base2 + "/updatedAt"] = Date.now();
      updates[base2 + "/updatedBy"] = by;
      updates[base2 + "/log/" + db().ref().push().key] = { t: Date.now(), by, what: `Gmail report: bill ${r.bill}` };
    }
  }
  if (Object.keys(updates).length) await db().ref().update(updates);
  return out;
}

exports.handler = async (event) => {
  const scheduled = !!(event.body && event.body.includes('"next_run"'));
  const key = (event.queryStringParameters || {}).key;
  if (!scheduled && key !== process.env.SYNC_SECRET) {
    return { statusCode: 401, body: "Unauthorized" };
  }
  try {
    const result = await runSync(scheduled ? "Gmail sync (hourly)" : "Gmail sync (manual)");
    console.log("gmail-sync", JSON.stringify(result));
    return { statusCode: 200, headers: { "Content-Type": "application/json" }, body: JSON.stringify({ ok: true, ...result }) };
  } catch (e) {
    console.error("gmail-sync failed", e);
    return { statusCode: 500, body: "Sync failed: " + e.message };
  }
};
