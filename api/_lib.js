// Shared helpers for /api/* (files starting with _ are not exposed as routes on Vercel)
// Env: MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET, MS_ORGANIZER
// Graph Application permissions (admin consent): Calendars.ReadWrite, Mail.Send

export const TZ = "SE Asia Standard Time"; // ICT (UTC+7)

export const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
export const clip = (s, n) => String(s ?? "").trim().slice(0, n);
export const isEmail = s => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s);
const num = (v, lo, hi) => Math.max(lo, Math.min(hi, Math.round(+v || 0)));

export const configured = () => !!(process.env.MS_ORGANIZER && process.env.MS_CLIENT_SECRET && process.env.MS_CLIENT_ID && process.env.MS_TENANT_ID);
export const readBody = req => typeof req.body === "string" ? JSON.parse(req.body || "{}") : (req.body || {});

export async function token() {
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

export async function graph(t, path, body) {
  const r = await fetch("https://graph.microsoft.com/v1.0" + path, {
    method: "POST",
    headers: { Authorization: "Bearer " + t, "Content-Type": "application/json", Prefer: `outlook.timezone="${TZ}"` },
    body: JSON.stringify(body)
  });
  if (!r.ok) throw new Error(`graph ${path} ${r.status} ${await r.text()}`);
  return r.status === 202 ? null : r.json();
}

export function sendMail(t, from, { to, subject, html, replyTo }) {
  return graph(t, `/users/${encodeURIComponent(from)}/sendMail`, {
    message: {
      subject, body: { contentType: "HTML", content: html },
      toRecipients: [{ emailAddress: { address: to } }],
      ...(replyTo ? { replyTo: [{ emailAddress: replyTo }] } : {})
    },
    saveToSentItems: true
  });
}

// Sanitize the assessment payload sent by the page
export function cleanScore(s) {
  if (!s || typeof s !== "object" || !Number.isFinite(+s.pct)) return null;
  const p = s.profile && typeof s.profile === "object" ? s.profile : {};
  return {
    pct: num(s.pct, 0, 100),
    level: clip(s.level, 40),
    profile: { erp: clip(p.erp, 100), ind: clip(p.ind, 80), size: clip(p.size, 40), age: clip(p.age, 60), plan: clip(p.plan, 80), time: clip(p.time, 40) },
    rec: s.rec && typeof s.rec === "object" ? {
      v: num(s.rec.v, 0, 2), label: clip(s.rec.label, 160),
      reasons: (Array.isArray(s.rec.reasons) ? s.rec.reasons : []).slice(0, 8).map(r => clip(r, 200)),
      opts: (Array.isArray(s.rec.opts) ? s.rec.opts : []).slice(0, 4).map(o => clip(o, 80))
    } : null,
    dims: (Array.isArray(s.dims) ? s.dims : []).slice(0, 4).map(d => ({ n: clip(d.n, 60), p: num(d.p, 0, 100) })),
    pains: (Array.isArray(s.pains) ? s.pains : []).slice(0, 3).map(x => ({ no: num(x.no, 1, 50), q: clip(x.q, 300), v: num(x.v, 1, 5), r: clip(x.r, 400) })),
    answers: (Array.isArray(s.answers) ? s.answers : []).slice(0, 30).map(a => ({ no: num(a.no, 1, 50), d: clip(a.d, 60), q: clip(a.q, 300), v: num(a.v, 1, 5) }))
  };
}

// HTML blocks
export const leadTag = s => (s && s.rec ? ["", "[Evaluate] ", "[ERP Replacement] "][s.rec.v] : "");
export const langOf = v => (v === "en" ? "en" : "th");
const TX = {
  th: { none: "ยังไม่ได้ทำแบบประเมิน", pains: "Top pain points &amp; recommendation", q: "ข้อ", rec: "แนะนำ", all: "คำตอบทั้งหมด" },
  en: { none: "Assessment not completed", pains: "Top pain points &amp; recommendations", q: "Q", rec: "Recommended", all: "All answers" }
};
export function scoreHtml(s, { answers = false, lang = "th" } = {}) {
  const x0 = TX[langOf(lang)];
  if (!s) return `<p><i>${x0.none}</i></p>`;
  const pr = s.profile;
  return `<p style="font-size:18px"><b>ERP Health Score: ${s.pct}%</b> (${esc(s.level)})</p>
  <p>ERP: ${esc(pr.erp || "-")} · Industry: ${esc(pr.ind || "-")} · Users: ${esc(pr.size || "-")} · Go-live: ${esc(pr.age || "-")}${pr.plan ? ` · Plan: ${esc(pr.plan)}` : ""}${pr.time ? ` · Timeline: ${esc(pr.time)}` : ""}</p>
  ${s.rec ? `<p style="padding:10px 12px;border-left:4px solid ${["#16855a", "#c77700", "#e0115f"][s.rec.v]};background:#f6f7fb"><b>${esc(s.rec.label)}</b><br>${s.rec.reasons.map(r => "• " + esc(r)).join("<br>")}${s.rec.opts.length ? `<br><i>${s.rec.opts.map(esc).join(" · ")}</i>` : ""}</p>` : ""}
  <ul>${s.dims.map(d => `<li>${esc(d.n)}: <b>${d.p}%</b></li>`).join("")}</ul>
  ${s.pains.length ? `<p><b>${x0.pains}</b></p><ol>${s.pains.map(x =>
    `<li><b>${x0.q} ${x.no} (${x.v}/5):</b> ${esc(x.q)}<br><span style="color:#555">${x0.rec}: ${esc(x.r)}</span></li>`).join("")}</ol>` : ""}
  ${answers && s.answers.length ? `<p><b>${x0.all}</b></p><table cellpadding="4" style="border-collapse:collapse">
    ${s.answers.map(a => `<tr><td>${a.no}</td><td>${esc(a.d)}</td><td>${esc(a.q)}</td><td style="text-align:right"><b>${a.v}/5</b></td></tr>`).join("")}</table>` : ""}`;
}

export function contactHtml(c) {
  const rows = [["ชื่อ", c.name], ["บริษัท", c.company], ["ตำแหน่ง", c.role], ["Email", c.email], ["โทร", c.phone], ["ERP", c.erp], ["Pain point", c.note], ["Source", c.src], ["Language", c.lang]]
    .filter(r => r[1] !== undefined);
  return `<table cellpadding="4">${rows.map(r => `<tr><td>${r[0]}</td><td>${esc(r[1] || "-")}</td></tr>`).join("")}</table>`;
}
