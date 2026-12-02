// POST /api/book — book a 20-min Teams consult with the ERP Self-Assessment attached
// 1) Check organizer is free  2) Create Teams meeting (invite goes to customer)  3) Lead email to organizer
import { leadTag, TZ, langOf, readBody, configured, clip, isEmail, token, graph, sendMail, cleanScore, scoreHtml, contactHtml, esc } from "./_lib.js";

const SLOTS = ["09:00","09:30","10:00","10:30","11:00","13:30","14:00","14:30","15:00","15:30","16:00","16:30"];
const pad = n => String(n).padStart(2, "0");

export default async function handler(req, res) {
  if (req.method !== "POST") return res.status(405).json({ error: "method" });
  if (!configured()) return res.status(503).json({ error: "not_configured" });

  let b; try { b = readBody(req); } catch { return res.status(400).json({ error: "invalid" }); }
  if (b.website) return res.status(200).json({ ok: true }); // honeypot

  const c = { name: clip(b.name, 100), company: clip(b.company, 150), role: clip(b.role, 100), email: clip(b.email, 150),
    phone: clip(b.phone, 40), erp: clip(b.erp, 100), note: clip(b.note, 1500), src: clip(b.src, 200), lang: langOf(b.lang) };
  const th = c.lang === "th";
  const date = clip(b.date, 10), time = clip(b.time, 5);
  if (!c.name || !c.company || !isEmail(c.email)) return res.status(400).json({ error: "invalid" });
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !SLOTS.includes(time)) return res.status(400).json({ error: "slot" });

  // Weekday, at least 2h ahead, within 30 days (ICT)
  const startUtc = new Date(`${date}T${time}:00+07:00`), now = Date.now();
  const dow = new Date(`${date}T12:00:00+07:00`).getUTCDay();
  if (isNaN(startUtc) || startUtc < now + 2 * 3600e3 || startUtc > now + 30 * 864e5 || dow === 0 || dow === 6)
    return res.status(400).json({ error: "slot" });

  const [h, m] = time.split(":").map(Number), endMin = h * 60 + m + 20;
  const start = `${date}T${time}:00`, end = `${date}T${pad(Math.floor(endMin / 60))}:${pad(endMin % 60)}:00`;
  const s = cleanScore(b.score);
  const org = process.env.MS_ORGANIZER;

  try {
    const t = await token();

    const sch = await graph(t, `/users/${encodeURIComponent(org)}/calendar/getSchedule`, {
      schedules: [org], startTime: { dateTime: start, timeZone: TZ }, endTime: { dateTime: end, timeZone: TZ }, availabilityViewInterval: 20
    });
    const items = sch?.value?.[0]?.scheduleItems || [];
    if (items.some(i => i.status && i.status !== "free")) return res.status(409).json({ error: "busy" });

    const ev = await graph(t, `/users/${encodeURIComponent(org)}/events`, {
      subject: th ? `ERP Health Check – Free Consult 20 นาที | ${c.company}` : `ERP Health Check – Free 20-min Consult | ${c.company}`,
      body: { contentType: "HTML", content: (th
        ? `<p>ขอบคุณที่จอง Free Consult 20 นาทีครับ ลิงก์ Microsoft Teams อยู่ในนัดหมายนี้</p>
           <p><b>Agenda:</b> ทบทวน Health Score (5 นาที) · Root cause &amp; quick-win (10 นาที) · Next step (5 นาที)</p>`
        : `<p>Thank you for booking a free 20-minute consult. The Microsoft Teams link is in this invitation.</p>
           <p><b>Agenda:</b> Review your Health Score (5 min) · Root causes &amp; quick wins (10 min) · Next steps (5 min)</p>`)
        + `<hr>${scoreHtml(s, { lang: c.lang })}<hr>${contactHtml({ ...c, src: undefined, lang: undefined })}` },
      start: { dateTime: start, timeZone: TZ }, end: { dateTime: end, timeZone: TZ },
      attendees: [{ emailAddress: { address: c.email, name: c.name }, type: "required" }],
      isOnlineMeeting: true, onlineMeetingProvider: "teamsForBusiness",
      allowNewTimeProposals: true, categories: ["ERP Health Check"]
    });

    await sendMail(t, org, {
      to: org,
      subject: `${leadTag(s)}[Lead] ERP Health Check – ${c.company}${s ? ` – Score ${s.pct}%` : ""} – นัด ${date} ${time}`,
      html: `<p>มีการจอง Free Consult ใหม่: <b>${esc(date)} ${esc(time)}</b> (ICT)</p>${contactHtml(c)}<hr>${scoreHtml(s, { answers: true })}
             <p>Teams: ${esc(ev?.onlineMeeting?.joinUrl || "-")}</p>`,
      replyTo: { address: c.email, name: c.name }
    });

    return res.status(200).json({ ok: true });
  } catch (e) {
    console.error(e);
    return res.status(502).json({ error: "graph" });
  }
}
