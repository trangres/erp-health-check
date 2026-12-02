// Vercel Serverless Function: POST /api/book
// Books a 20-min Teams consult in the organizer's M365 calendar via Microsoft Graph
// and emails the lead (with ERP Health Score) to the organizer.
//
// Required Vercel Environment Variables:
//   MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET  (Entra ID app registration)
//   MS_ORGANIZER  e.g. ank@crosspointsol.com
// Graph Application permissions (admin consent): Calendars.ReadWrite, Mail.Send

const TZ = "SE Asia Standard Time"; // Windows time zone id for ICT (UTC+7)
const SLOTS = ["09:00","09:30","10:00","10:30","11:00","13:30","14:00","14:30","15:00","15:30","16:00","16:30"];

const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const clip = (s, n) => String(s ?? "").trim().slice(0, n);
const pad = n => String(n).padStart(2, "0");

async function token() {
  const { MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET } = process.env;
  const r = await fetch(`https://login.microsoftonline.com/${MS_TENANT_ID}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: MS_CLIENT_ID, client_secret: MS_CLIENT_SECRET,
      scope: "https://graph.microsoft.com/.default", grant_type: "client_credentials"
    })
  });
  if (!r.ok) throw new Error("token " + r.status);
  return (await r.json()).access_token;
}

async function graph(t, path, body) {
  const r = await fetch("https://graph.microsoft.com/v1.0" + path, {
    method: "POST",
    headers: { Authorization: "Bearer " + t, "Content-Type": "application/json", Prefer: `outlook.timezone="${TZ}"` },
    body: JSON.stringify(body)
  });
  if (!r.ok) throw new Error(`graph ${path} ${r.status} ${await r.text()}`);
  return r.status === 202 ? null : r.json();
}

export default async function handler(req, res) {
  if (req.method !== "POST") return res.status(405).json({ error: "method" });
  const org = process.env.MS_ORGANIZER;
  if (!org || !process.env.MS_CLIENT_SECRET) return res.status(503).json({ error: "not_configured" });

  const b = typeof req.body === "string" ? JSON.parse(req.body || "{}") : (req.body || {});
  if (b.website) return res.status(200).json({ ok: true }); // honeypot: bots fill hidden field

  const name = clip(b.name, 100), company = clip(b.company, 150), email = clip(b.email, 150);
  const phone = clip(b.phone, 40), role = clip(b.role, 100), erp = clip(b.erp, 100), note = clip(b.note, 1500);
  const date = clip(b.date, 10), time = clip(b.time, 5);

  if (!name || !company || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return res.status(400).json({ error: "invalid" });
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !SLOTS.includes(time)) return res.status(400).json({ error: "slot" });

  // Slot must be a weekday, in the future, within 30 days (ICT)
  const startUtc = new Date(`${date}T${time}:00+07:00`);
  const now = Date.now(), dow = new Date(`${date}T12:00:00+07:00`).getUTCDay();
  if (isNaN(startUtc) || startUtc < now + 2 * 3600e3 || startUtc > now + 30 * 864e5 || dow === 0 || dow === 6)
    return res.status(400).json({ error: "slot" });

  const [h, m] = time.split(":").map(Number);
  const endMin = h * 60 + m + 20;
  const start = `${date}T${time}:00`, end = `${date}T${pad(Math.floor(endMin / 60))}:${pad(endMin % 60)}:00`;

  // Score payload (optional – only if the visitor completed the assessment)
  const s = b.score && typeof b.score === "object" ? b.score : null;
  const pct = s && Number.isFinite(+s.pct) ? Math.max(0, Math.min(100, Math.round(+s.pct))) : null;
  const dims = s && Array.isArray(s.dims) ? s.dims.slice(0, 4).map(d => ({ n: clip(d.n, 60), p: Math.max(0, Math.min(100, Math.round(+d.p || 0))) })) : [];
  const pains = s && Array.isArray(s.pains) ? s.pains.slice(0, 3).map(p => clip(p, 300)) : [];
  const level = s ? clip(s.level, 40) : "";

  const scoreHtml = pct === null ? "<p><i>ยังไม่ได้ทำแบบประเมิน</i></p>" :
    `<p><b>ERP Health Score: ${pct}%</b> (${esc(level)})</p>
     <ul>${dims.map(d => `<li>${esc(d.n)}: ${d.p}%</li>`).join("")}</ul>
     ${pains.length ? `<p><b>Top pain points</b></p><ol>${pains.map(p => `<li>${esc(p)}</li>`).join("")}</ol>` : ""}`;

  const details = `<table cellpadding="4">
    <tr><td>ชื่อ</td><td>${esc(name)}</td></tr><tr><td>บริษัท</td><td>${esc(company)}</td></tr>
    <tr><td>ตำแหน่ง</td><td>${esc(role || "-")}</td></tr><tr><td>Email</td><td>${esc(email)}</td></tr>
    <tr><td>โทร</td><td>${esc(phone || "-")}</td></tr><tr><td>ERP</td><td>${esc(erp || "-")}</td></tr>
    <tr><td>Pain point</td><td>${esc(note || "-")}</td></tr></table>`;

  try {
    const t = await token();

    // 1) Check organizer is free
    const sch = await graph(t, `/users/${encodeURIComponent(org)}/calendar/getSchedule`, {
      schedules: [org], startTime: { dateTime: start, timeZone: TZ }, endTime: { dateTime: end, timeZone: TZ }, availabilityViewInterval: 20
    });
    const items = sch?.value?.[0]?.scheduleItems || [];
    if (items.some(i => i.status && i.status !== "free")) return res.status(409).json({ error: "busy" });

    // 2) Create Teams meeting – Outlook sends the invite to the customer
    const ev = await graph(t, `/users/${encodeURIComponent(org)}/events`, {
      subject: `ERP Health Check – Free Consult 20 นาที | ${company}`,
      body: { contentType: "HTML", content:
        `<p>ขอบคุณที่จอง Free Consult 20 นาทีกับเราครับ ลิงก์ Microsoft Teams อยู่ในนัดหมายนี้</p>
         <p><b>Agenda:</b> ทบทวน Health Score (5 นาที) · Root cause & quick-win (10 นาที) · Next step (5 นาที)</p>
         <hr>${scoreHtml}<hr>${details}` },
      start: { dateTime: start, timeZone: TZ }, end: { dateTime: end, timeZone: TZ },
      attendees: [{ emailAddress: { address: email, name }, type: "required" }],
      isOnlineMeeting: true, onlineMeetingProvider: "teamsForBusiness",
      allowNewTimeProposals: true, categories: ["ERP Health Check"]
    });

    // 3) Notify organizer with the lead
    await graph(t, `/users/${encodeURIComponent(org)}/sendMail`, {
      message: {
        subject: `[Lead] ERP Health Check – ${company}${pct === null ? "" : ` – Score ${pct}%`} – ${date} ${time}`,
        body: { contentType: "HTML", content: `<p>มีการจอง Free Consult ใหม่: <b>${esc(date)} ${esc(time)}</b> (ICT)</p>${scoreHtml}${details}<p>Teams: ${esc(ev?.onlineMeeting?.joinUrl || "-")}</p>` },
        toRecipients: [{ emailAddress: { address: org } }],
        replyTo: [{ emailAddress: { address: email, name } }]
      },
      saveToSentItems: false
    });

    return res.status(200).json({ ok: true });
  } catch (e) {
    console.error(e);
    return res.status(502).json({ error: "graph" });
  }
}
