// POST /api/assess — submit ERP Self-Assessment only (no appointment)
// 1) Lead email with full answers to the organizer  2) Result report email to the customer
import { esc, readBody, configured, clip, isEmail, token, sendMail, cleanScore, scoreHtml, contactHtml } from "./_lib.js";

export default async function handler(req, res) {
  if (req.method !== "POST") return res.status(405).json({ error: "method" });
  if (!configured()) return res.status(503).json({ error: "not_configured" });

  let b; try { b = readBody(req); } catch { return res.status(400).json({ error: "invalid" }); }
  if (b.website) return res.status(200).json({ ok: true }); // honeypot

  const c = { name: clip(b.name, 100), company: clip(b.company, 150), email: clip(b.email, 150), phone: clip(b.phone, 40) };
  const s = cleanScore(b.score);
  if (!c.name || !c.company || !isEmail(c.email) || !s) return res.status(400).json({ error: "invalid" });

  const org = process.env.MS_ORGANIZER;
  try {
    const t = await token();
    await sendMail(t, org, {
      to: org,
      subject: `[Lead] ERP Self-Assessment – ${c.company} – Score ${s.pct}%`,
      html: `<p>มีผู้ส่งผล ERP Self-Assessment (ยังไม่ได้จองนัด)</p>${contactHtml(c)}<hr>${scoreHtml(s, { answers: true })}`,
      replyTo: { address: c.email, name: c.name }
    });
    await sendMail(t, org, {
      to: c.email,
      subject: `ผล ERP Health Check ของคุณ: ${s.pct}%`,
      html: `<p>เรียนคุณ ${esc(c.name)}</p>
        <p>ขอบคุณที่ทำแบบประเมิน ERP Health Check ครับ ด้านล่างคือสรุปผลและ recommendation เบื้องต้น</p>
        ${scoreHtml(s)}
        <p>หากต้องการคุยผลกับ Solution Architect จอง Free Consult 20 นาทีได้ที่ <a href="https://healthcheck.crosspointsol.com/#book">healthcheck.crosspointsol.com</a> หรือ reply email นี้ได้เลยครับ</p>
        <p style="color:#777;font-size:12px">Score เป็นการประเมินเบื้องต้นจากคำตอบของคุณ ไม่ใช่ผลการตรวจระบบจริง</p>`
    });
    return res.status(200).json({ ok: true });
  } catch (e) {
    console.error(e);
    return res.status(502).json({ error: "graph" });
  }
}
