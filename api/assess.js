// POST /api/assess — submit ERP Self-Assessment only (no appointment)
// 1) Lead email with full answers to the organizer  2) Result report email to the customer
import { leadTag, esc, langOf, readBody, configured, clip, isEmail, token, sendMail, cleanScore, scoreHtml, contactHtml } from "./_lib.js";

export default async function handler(req, res) {
  if (req.method !== "POST") return res.status(405).json({ error: "method" });
  if (!configured()) return res.status(503).json({ error: "not_configured" });

  let b; try { b = readBody(req); } catch { return res.status(400).json({ error: "invalid" }); }
  if (b.website) return res.status(200).json({ ok: true }); // honeypot

  const lang = langOf(b.lang);
  const c = { name: clip(b.name, 100), company: clip(b.company, 150), email: clip(b.email, 150), phone: clip(b.phone, 40), src: clip(b.src, 200), lang };
  const s = cleanScore(b.score);
  if (!c.name || !c.company || !isEmail(c.email) || !s) return res.status(400).json({ error: "invalid" });

  const org = process.env.MS_ORGANIZER;
  try {
    const t = await token();
    await sendMail(t, org, {
      to: org,
      subject: `${leadTag(s)}[Lead] ERP Self-Assessment – ${c.company} – Score ${s.pct}%`,
      html: `<p>มีผู้ส่งผล ERP Self-Assessment (ยังไม่ได้จองนัด)</p>${contactHtml(c)}<hr>${scoreHtml(s, { answers: true })}`,
      replyTo: { address: c.email, name: c.name }
    });
    const th = lang === "th";
    await sendMail(t, org, {
      to: c.email,
      subject: th ? `ผล ERP Health Check ของคุณ: ${s.pct}%` : `Your ERP Health Check result: ${s.pct}%`,
      html: th
        ? `<p>เรียนคุณ ${esc(c.name)}</p>
           <p>ขอบคุณที่ทำแบบประเมิน ERP Health Check ครับ ด้านล่างคือสรุปผลและ recommendation เบื้องต้น</p>
           ${scoreHtml(s, { lang })}
           <p>หากต้องการคุยผลกับ Solution Architect จอง Free Consult 20 นาทีได้ที่ <a href="https://healthcheck.crosspointsol.com/#book">healthcheck.crosspointsol.com</a> หรือ reply email นี้ได้เลยครับ</p>
           <p style="color:#777;font-size:12px">Score เป็นการประเมินเบื้องต้นจากคำตอบของคุณ ไม่ใช่ผลการตรวจระบบจริง</p>`
        : `<p>Dear ${esc(c.name)},</p>
           <p>Thank you for completing the ERP Health Check. Below is your summary with initial recommendations.</p>
           ${scoreHtml(s, { lang })}
           <p>To discuss your results with a Solution Architect, book a free 20-minute consult at <a href="https://healthcheck.crosspointsol.com/?lang=en#book">healthcheck.crosspointsol.com</a> or simply reply to this email.</p>
           <p style="color:#777;font-size:12px">This score is a preliminary self-assessment based on your answers, not a technical audit of your system.</p>`
    });
    return res.status(200).json({ ok: true });
  } catch (e) {
    console.error(e);
    return res.status(502).json({ error: "graph" });
  }
}
