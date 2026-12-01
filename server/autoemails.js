// ─── Administration: Automatic Emails ───────────────────────────────────────
//
// Recurring, scheduled emails that go out on a fixed day of each month (e.g. the
// monthly "17 North Cash Excess" request to the property manager on the 1st).
// Each definition carries a recipient, cc list, subject, body (with month
// tokens), an optional set of attachments, and a send day. An in-process
// scheduler sends each enabled definition once per calendar month on/after its
// send day (Pacific time, from 7am). Every send is logged in auto_email_sends,
// keyed by (email_id, period), so a definition can never go out twice in a
// month — whether fired by the scheduler, a single "Send" button, or "Send all".
//
// Transport:
//   • graph  (default) — Microsoft Graph app-only Mail.Send from a real Outlook
//                        mailbox (jyun@banyanres.com), saved to Sent Items. This
//                        is what external/vendor-facing mail uses so it comes
//                        from banyanres.com with proper reply-to.
//   • resend           — Resend HTTP API (banyanportal.com verified domain).
//
// Month tokens (resolved for the send period, Pacific time):
//   {MONTH} {MONTH_LONG} {MONTH_NUM}  — the month the email is sent in
//   {PREV_MONTH} {PREV_MONTH_LONG}    — the prior month (e.g. the report month)
//   {NEXT_MONTH} {NEXT_MONTH_LONG}
//   {YEAR}

const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MON_LONG = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const EMAIL_RE = /^[^@\s]+@[^@\s]+\.[^@\s]+$/;

const DEFAULT_SIGNATURE =
  'Jimmy Yun\n' +
  'Chief Accounting Officer\n' +
  'Banyan Residential, LLC\n' +
  'M: 714.321.6021\n' +
  '2381 Rosecrans Ave Suite 425, El Segundo, CA 90245';

// Image signature (Jimmy's branded Banyan signature). Shared across every
// automatic email: embedded inline (CID) when sent, so it renders without the
// recipient having to "download images". A committed PNG is the default; an
// Admin can replace it from the page (stored in auto_email_config.sig_image).
const fs = require('fs');
const path = require('path');
const SIG_ASSET = path.join(__dirname, 'assets', 'auto-email-signature.png');
const SIG_CID = 'ae-signature';
const SIG_WIDTH = 480; // display width in px (native is 678 — downscaled for email)

function signatureImage(db) {
  try {
    const row = db.prepare('SELECT sig_filename, sig_mime, sig_image FROM auto_email_config WHERE id = 1').get();
    if (row && row.sig_image && row.sig_image.length) {
      return { filename: row.sig_filename || 'signature.png', mime: row.sig_mime || 'image/png', content: row.sig_image, source: 'custom' };
    }
  } catch (e) { /* table may not exist yet */ }
  try {
    if (fs.existsSync(SIG_ASSET)) return { filename: 'signature.png', mime: 'image/png', content: fs.readFileSync(SIG_ASSET), source: 'default' };
  } catch (e) { /* ignore */ }
  return null;
}
function sigImgHtml(src) {
  return '<div style="margin-top:16px"><img src="' + src + '" alt="Jimmy Yun - Banyan Residential, LLC" width="' + SIG_WIDTH + '" style="width:' + SIG_WIDTH + 'px;max-width:100%;height:auto;border:0;display:block"></div>';
}

// ── date helpers ──────────────────────────────────────────────────────────────
function pacificNow() {
  const parts = new Intl.DateTimeFormat('en-CA', {
    timeZone: 'America/Los_Angeles', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', hour12: false,
  }).formatToParts(new Date());
  const g = (t) => (parts.find((p) => p.type === t) || {}).value;
  return { year: Number(g('year')), month: Number(g('month')), day: Number(g('day')), hour: Number(g('hour')) % 24 };
}
function currentPeriod() { const n = pacificNow(); return n.year + '-' + String(n.month).padStart(2, '0'); }
function parsePeriod(period) {
  const m = /^(\d{4})-(\d{2})$/.exec(String(period || ''));
  if (!m) { const n = pacificNow(); return { y: n.year, m: n.month }; }
  return { y: Number(m[1]), m: Number(m[2]) };
}

// ── token rendering ───────────────────────────────────────────────────────────
function tokenMap(period) {
  const { y, m } = parsePeriod(period);
  const prevM = m === 1 ? 12 : m - 1, prevY = m === 1 ? y - 1 : y;
  const nextM = m === 12 ? 1 : m + 1, nextY = m === 12 ? y + 1 : y;
  return {
    '{MONTH}': MON[m - 1], '{MONTH_LONG}': MON_LONG[m - 1], '{MONTH_NUM}': String(m),
    '{PREV_MONTH}': MON[prevM - 1], '{PREV_MONTH_LONG}': MON_LONG[prevM - 1],
    '{NEXT_MONTH}': MON[nextM - 1], '{NEXT_MONTH_LONG}': MON_LONG[nextM - 1],
    '{YEAR}': String(y), '{PREV_YEAR}': String(prevY), '{NEXT_YEAR}': String(nextY),
  };
}
function renderTokens(text, period) {
  const map = tokenMap(period);
  return String(text || '').replace(/\{[A-Z_]+\}/g, (t) => (t in map ? map[t] : t));
}
function escapeHtml(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
// Plain-text body -> simple, email-client-safe HTML. The signature is either an
// image (sigImageSrc: a cid: reference when sending, or a data: URI for preview)
// or, when no image is available, the plain-text signature.
function bodyToHtml(bodyText, signature, sigImageSrc) {
  const blocks = String(bodyText || '').replace(/\r\n/g, '\n').split(/\n{2,}/);
  const paras = blocks.map((b) => '<p style="margin:0 0 12px 0">' + escapeHtml(b).replace(/\n/g, '<br>') + '</p>').join('');
  let sig = '';
  if (sigImageSrc) {
    sig = sigImgHtml(sigImageSrc);
  } else if (signature && String(signature).trim()) {
    sig = '<p style="margin:16px 0 0 0;color:#444">' + escapeHtml(signature).replace(/\n/g, '<br>') + '</p>';
  }
  return '<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#1a1a1a">' + paras + sig + '</div>';
}

// ── Microsoft Graph (app-only Mail.Send) ──────────────────────────────────────
async function graphToken() {
  const t = process.env.MS_TENANT_ID, c = process.env.MS_CLIENT_ID, s = process.env.MS_CLIENT_SECRET;
  if (!t || !c || !s) return null;
  const r = await fetch('https://login.microsoftonline.com/' + t + '/oauth2/v2.0/token', {
    method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: c, client_secret: s, scope: 'https://graph.microsoft.com/.default', grant_type: 'client_credentials' }),
  });
  if (!r.ok) throw new Error('Graph token ' + r.status + ': ' + (await r.text()).slice(0, 200));
  return (await r.json()).access_token;
}
function graphConfigured() { return !!(process.env.MS_TENANT_ID && process.env.MS_CLIENT_ID && process.env.MS_CLIENT_SECRET); }

// msg = { to[], cc[], subject, html, attachments:[{filename,mime,content(Buffer)}] }
async function graphSendMail(mailbox, msg) {
  const token = await graphToken();
  if (!token) return { ok: false, reason: 'Graph not configured (MS_TENANT_ID/MS_CLIENT_ID/MS_CLIENT_SECRET)' };
  const url = 'https://graph.microsoft.com/v1.0/users/' + encodeURIComponent(mailbox) + '/sendMail';
  const body = {
    message: {
      subject: msg.subject,
      body: { contentType: 'HTML', content: msg.html },
      toRecipients: (msg.to || []).map((a) => ({ emailAddress: { address: a } })),
      ccRecipients: (msg.cc || []).map((a) => ({ emailAddress: { address: a } })),
      attachments: (msg.attachments || []).map((a) => {
        const att = {
          '@odata.type': '#microsoft.graph.fileAttachment',
          name: a.filename, contentType: a.mime || 'application/octet-stream',
          contentBytes: Buffer.isBuffer(a.content) ? a.content.toString('base64') : String(a.content),
        };
        if (a.cid) { att.isInline = true; att.contentId = a.cid; }
        return att;
      }),
    },
    saveToSentItems: true,
  };
  try {
    const r = await fetch(url, { method: 'POST', headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
    if (r.status >= 200 && r.status < 300) return { ok: true };
    return { ok: false, reason: 'Graph sendMail ' + r.status + ': ' + (await r.text()).slice(0, 300) };
  } catch (e) { return { ok: false, reason: e.message }; }
}

async function resendSend(ctx, fromName, msg) {
  const apiKey = ctx.getResendKey && ctx.getResendKey();
  if (!apiKey) return { ok: false, reason: 'RESEND_API_KEY not configured' };
  const fromSetting = (ctx.getFromEmail && ctx.getFromEmail()) || '';
  const m = String(fromSetting).match(/<([^>]+)>/);
  const addr = m ? m[1] : String(fromSetting).trim();
  const body = {
    from: (fromName || 'CloudLedger') + ' <' + addr + '>',
    to: msg.to || [], cc: msg.cc || [], subject: msg.subject, html: msg.html,
    attachments: (msg.attachments || []).map((a) => {
      const att = { filename: a.filename, content: Buffer.isBuffer(a.content) ? a.content.toString('base64') : String(a.content) };
      if (a.cid) att.content_id = a.cid;
      return att;
    }),
  };
  try {
    const r = await fetch('https://api.resend.com/emails', { method: 'POST', headers: { Authorization: 'Bearer ' + apiKey, 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
    if (!r.ok) return { ok: false, reason: 'Resend ' + r.status + ': ' + (await r.text()).slice(0, 300) };
    return { ok: true };
  } catch (e) { return { ok: false, reason: e.message }; }
}

// ── storage ───────────────────────────────────────────────────────────────────
function ensureTables(db) {
  db.exec(`CREATE TABLE IF NOT EXISTS auto_emails (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL,
      to_addr TEXT NOT NULL,
      cc TEXT,
      subject TEXT NOT NULL,
      body TEXT NOT NULL,
      signature TEXT,
      send_day INTEGER NOT NULL DEFAULT 1,
      transport TEXT NOT NULL DEFAULT 'graph',
      mailbox TEXT NOT NULL DEFAULT 'jyun@banyanres.com',
      from_name TEXT DEFAULT 'Jimmy Yun',
      enabled INTEGER NOT NULL DEFAULT 1,
      archived INTEGER NOT NULL DEFAULT 0,
      sort_order INTEGER DEFAULT 0,
      created_by TEXT, created_at TEXT DEFAULT (datetime('now')),
      updated_by TEXT, updated_at TEXT DEFAULT (datetime('now'))
    );
    CREATE TABLE IF NOT EXISTS auto_email_attachments (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      email_id INTEGER NOT NULL,
      filename TEXT NOT NULL,
      mime TEXT,
      size INTEGER,
      content BLOB NOT NULL,
      created_at TEXT DEFAULT (datetime('now'))
    );
    CREATE TABLE IF NOT EXISTS auto_email_sends (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      email_id INTEGER NOT NULL,
      period TEXT NOT NULL,
      status TEXT NOT NULL,          -- sending | sent | failed
      to_addr TEXT, cc TEXT, subject TEXT,
      trigger TEXT,                  -- auto | manual | manual-all
      error TEXT, sent_by TEXT,
      sent_at TEXT DEFAULT (datetime('now')),
      UNIQUE(email_id, period)
    );
    CREATE TABLE IF NOT EXISTS auto_email_config (
      id INTEGER PRIMARY KEY CHECK (id = 1),
      sig_filename TEXT, sig_mime TEXT, sig_image BLOB,
      updated_by TEXT, updated_at TEXT DEFAULT (datetime('now'))
    );`);

  // Seed the "17 North Cash Excess" monthly request once. Seeded with auto-send
  // OFF so the first live send is a deliberate manual action; flip Enabled on
  // afterward for hands-off monthly delivery.
  const exists = db.prepare("SELECT id FROM auto_emails WHERE name = '17 North Cash Excess'").get();
  if (!exists) {
    db.prepare(`INSERT INTO auto_emails
        (name, to_addr, cc, subject, body, signature, send_day, transport, mailbox, from_name, enabled, archived, sort_order, created_by)
        VALUES (?, ?, ?, ?, ?, ?, 1, 'graph', 'jyun@banyanres.com', 'Jimmy Yun', 0, 0, 0, 'seed')`).run(
      '17 North Cash Excess',
      'derek.lehn@mark-taylor.com',
      'WMyers@banyanres.com',
      '17 North Cash Excess',
      'Hi Derek,\n\nPlease send us the {PREV_MONTH} cash excess report as soon as you can since we need to transfer the funds to the interest reserve account before {MONTH_NUM}/3.\n\nThanks.',
      DEFAULT_SIGNATURE,
    );
  }
}

function attMeta(db, id) {
  return db.prepare('SELECT id, filename, mime, size FROM auto_email_attachments WHERE email_id = ? ORDER BY id').all(id);
}
function attFull(db, id) {
  return db.prepare('SELECT filename, mime, content FROM auto_email_attachments WHERE email_id = ? ORDER BY id').all(id);
}
function rowForClient(db, r, period, sigDataUri) {
  const dataUri = sigDataUri !== undefined ? sigDataUri : (() => {
    const sig = signatureImage(db);
    return sig ? 'data:' + sig.mime + ';base64,' + sig.content.toString('base64') : null;
  })();
  return Object.assign({}, r, {
    attachments: attMeta(db, r.id),
    preview_subject: renderTokens(r.subject, period),
    preview_html: bodyToHtml(renderTokens(r.body, period), r.signature, dataUri),
    period,
  });
}
function listEmails(db) {
  ensureTables(db);
  return db.prepare('SELECT * FROM auto_emails WHERE archived = 0 ORDER BY sort_order, id').all();
}
function getEmail(db, id) {
  return db.prepare('SELECT * FROM auto_emails WHERE id = ? AND archived = 0').get(id);
}
function lastSend(db, id) {
  return db.prepare('SELECT period, status, error, sent_at, sent_by, trigger, to_addr FROM auto_email_sends WHERE email_id = ? ORDER BY sent_at DESC LIMIT 1').get(id);
}

function validate(p) {
  const name = String(p.name || '').trim();
  if (!name) throw new Error('Name is required');
  const to = String(p.to_addr || '').trim();
  if (!EMAIL_RE.test(to)) throw new Error('To must be a valid email address');
  const cc = String(p.cc || '').split(',').map((s) => s.trim()).filter(Boolean);
  for (const a of cc) if (!EMAIL_RE.test(a)) throw new Error('CC "' + a + '" is not a valid email address');
  const subject = String(p.subject || '').trim();
  if (!subject) throw new Error('Subject is required');
  const body = String(p.body || '');
  if (!body.trim()) throw new Error('Body is required');
  let day = Math.round(Number(p.send_day));
  if (!(day >= 1 && day <= 28)) throw new Error('Send day must be between 1 and 28');
  const transport = p.transport === 'resend' ? 'resend' : 'graph';
  const mailbox = String(p.mailbox || 'jyun@banyanres.com').trim();
  if (transport === 'graph' && !EMAIL_RE.test(mailbox)) throw new Error('Mailbox must be a valid email address for Graph sending');
  return {
    name, to_addr: to, cc: cc.join(', '), subject, body,
    signature: p.signature == null ? DEFAULT_SIGNATURE : String(p.signature),
    send_day: day, transport, mailbox,
    from_name: String(p.from_name || 'Jimmy Yun').trim() || 'Jimmy Yun',
    enabled: p.enabled ? 1 : 0,
  };
}

// ── send ──────────────────────────────────────────────────────────────────────
// Atomically claim (email_id, period). Returns false when it is already sent or
// in flight (a prior failed attempt may be retried).
function claim(db, id, period, trigger, who) {
  const tx = db.transaction(() => {
    const cur = db.prepare('SELECT status FROM auto_email_sends WHERE email_id = ? AND period = ?').get(id, period);
    if (cur && cur.status !== 'failed') return false;
    db.prepare(`INSERT INTO auto_email_sends (email_id, period, status, trigger, sent_by, sent_at)
        VALUES (?, ?, 'sending', ?, ?, datetime('now'))
        ON CONFLICT(email_id, period) DO UPDATE SET status='sending', trigger=excluded.trigger, sent_by=excluded.sent_by, error=NULL, sent_at=datetime('now')`)
      .run(id, period, trigger, who);
    return true;
  });
  return tx();
}

async function sendOne(ctx, def, period, trigger, who, opts) {
  const { db } = ctx;
  const o = opts || {};
  if (o.force) db.prepare("UPDATE auto_email_sends SET status='failed', error='reset for manual resend' WHERE email_id = ? AND period = ?").run(def.id, period);
  if (!claim(db, def.id, period, trigger, who)) {
    const prev = db.prepare('SELECT status FROM auto_email_sends WHERE email_id = ? AND period = ?').get(def.id, period);
    return { ok: false, reason: 'Already ' + ((prev && prev.status) || 'sent') + ' for ' + period + ' (use Resend to force)' };
  }
  const to = [def.to_addr];
  const cc = String(def.cc || '').split(',').map((s) => s.trim()).filter(Boolean);
  const subject = renderTokens(def.subject, period);
  const sig = signatureImage(db);
  const html = bodyToHtml(renderTokens(def.body, period), def.signature, sig ? 'cid:' + SIG_CID : null);
  const attachments = attFull(db, def.id).map((a) => ({ filename: a.filename, mime: a.mime, content: a.content }));
  if (sig) attachments.push({ filename: sig.filename, mime: sig.mime, content: sig.content, cid: SIG_CID });
  let res;
  try {
    if ((def.transport || 'graph') === 'graph') res = await graphSendMail(def.mailbox || 'jyun@banyanres.com', { to, cc, subject, html, attachments });
    else res = await resendSend(ctx, def.from_name, { to, cc, subject, html, attachments });
  } catch (e) { res = { ok: false, reason: e.message }; }
  db.prepare("UPDATE auto_email_sends SET status = ?, to_addr = ?, cc = ?, subject = ?, error = ?, sent_at = datetime('now') WHERE email_id = ? AND period = ?")
    .run(res.ok ? 'sent' : 'failed', def.to_addr, def.cc, subject, res.ok ? null : res.reason, def.id, period);
  console.log('[auto-email] ' + trigger + ' "' + def.name + '" ' + period + ' -> ' + def.to_addr + ': ' + (res.ok ? 'sent' : 'FAILED ' + res.reason));
  return res;
}

// ── scheduler ─────────────────────────────────────────────────────────────────
// Every 30 min. Sends each enabled definition once per month, on/after its send
// day (Pacific, from 7am). Guards against a late burst: the auto-send window is
// the send day through the 10th day after it — outside that window a missed
// month is sent manually from the page instead.
async function tick(ctx) {
  const { db } = ctx;
  try {
    ensureTables(db);
    const now = pacificNow();
    if (now.hour < 7) return;
    const period = currentPeriod();
    for (const def of listEmails(db)) {
      if (!def.enabled) continue;
      if (now.day < def.send_day || now.day > def.send_day + 10) continue;
      const cur = db.prepare('SELECT status FROM auto_email_sends WHERE email_id = ? AND period = ?').get(def.id, period);
      if (cur && cur.status !== 'failed') continue;
      await sendOne(ctx, def, period, 'auto', 'scheduler');
    }
  } catch (e) { console.error('[auto-email] scheduler error: ' + e.message); }
}
function startScheduler(ctx) {
  if (process.env.AUTO_EMAIL_SCHEDULER === 'off') { console.log('[auto-email] scheduler disabled by env'); return; }
  setTimeout(() => tick(ctx), 90 * 1000);
  setInterval(() => tick(ctx), 30 * 60 * 1000);
  console.log('[auto-email] scheduler started');
}

// ── routes ────────────────────────────────────────────────────────────────────
function registerAutoEmailRoutes(app, ctx) {
  const { db, auth, requireRole } = ctx;
  const multer = require('multer');
  const memUpload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 15 * 1024 * 1024 } });
  ensureTables(db);
  const who = (req) => (req.user && (req.user.email || req.user.name)) || 'system';
  const BOTH = ['Admin', 'Accountant'];

  // List all definitions with rendered preview + attachments + last send.
  app.get('/api/admin/auto-emails', auth, requireRole(...BOTH), (req, res) => {
    try {
      const period = currentPeriod();
      const sig = signatureImage(db);
      const sigDataUri = sig ? 'data:' + sig.mime + ';base64,' + sig.content.toString('base64') : null;
      const rows = listEmails(db).map((r) => Object.assign(rowForClient(db, r, period, sigDataUri), { last_send: lastSend(db, r.id) }));
      res.json({
        emails: rows, period, today: pacificNow(),
        graph_configured: graphConfigured(),
        resend_configured: !!(ctx.getResendKey && ctx.getResendKey()),
        signature: sig ? { present: true, source: sig.source, filename: sig.filename, data_uri: sigDataUri } : { present: false },
      });
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  app.post('/api/admin/auto-emails', auth, requireRole('Admin'), (req, res) => {
    try {
      const v = validate(req.body || {});
      const maxOrder = db.prepare('SELECT COALESCE(MAX(sort_order), 0) AS m FROM auto_emails WHERE archived = 0').get().m;
      const r = db.prepare(`INSERT INTO auto_emails
          (name, to_addr, cc, subject, body, signature, send_day, transport, mailbox, from_name, enabled, sort_order, created_by, updated_by)
          VALUES (@name,@to_addr,@cc,@subject,@body,@signature,@send_day,@transport,@mailbox,@from_name,@enabled,@sort_order,@who,@who)`)
        .run(Object.assign(v, { sort_order: maxOrder + 1, who: who(req) }));
      res.json(rowForClient(db, getEmail(db, r.lastInsertRowid), currentPeriod()));
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  app.put('/api/admin/auto-emails/:id', auth, requireRole('Admin'), (req, res) => {
    try {
      const def = getEmail(db, Number(req.params.id));
      if (!def) return res.status(404).json({ error: 'Not found' });
      const v = validate(Object.assign({}, def, req.body || {}));
      db.prepare(`UPDATE auto_emails SET name=@name, to_addr=@to_addr, cc=@cc, subject=@subject, body=@body,
          signature=@signature, send_day=@send_day, transport=@transport, mailbox=@mailbox, from_name=@from_name,
          enabled=@enabled, updated_by=@who, updated_at=datetime('now') WHERE id=@id`)
        .run(Object.assign(v, { id: def.id, who: who(req) }));
      res.json(rowForClient(db, getEmail(db, def.id), currentPeriod()));
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  // Enable / disable auto-send (quick toggle).
  app.post('/api/admin/auto-emails/:id/enabled', auth, requireRole('Admin'), (req, res) => {
    try {
      const def = getEmail(db, Number(req.params.id));
      if (!def) return res.status(404).json({ error: 'Not found' });
      db.prepare("UPDATE auto_emails SET enabled = ?, updated_by = ?, updated_at = datetime('now') WHERE id = ?")
        .run(req.body && req.body.enabled ? 1 : 0, who(req), def.id);
      res.json({ ok: true, enabled: req.body && req.body.enabled ? 1 : 0 });
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  app.delete('/api/admin/auto-emails/:id', auth, requireRole('Admin'), (req, res) => {
    try {
      db.prepare("UPDATE auto_emails SET archived = 1, updated_by = ?, updated_at = datetime('now') WHERE id = ?").run(who(req), Number(req.params.id));
      res.json({ ok: true });
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  // Attachments: upload, list, download, delete.
  app.post('/api/admin/auto-emails/:id/attachments', auth, requireRole('Admin'), memUpload.array('files', 10), (req, res) => {
    try {
      const def = getEmail(db, Number(req.params.id));
      if (!def) return res.status(404).json({ error: 'Not found' });
      const files = req.files || [];
      if (!files.length) return res.status(400).json({ error: 'No files uploaded' });
      const ins = db.prepare('INSERT INTO auto_email_attachments (email_id, filename, mime, size, content) VALUES (?, ?, ?, ?, ?)');
      for (const f of files) ins.run(def.id, f.originalname, f.mimetype || 'application/octet-stream', f.size, f.buffer);
      res.json({ uploaded: files.length, attachments: attMeta(db, def.id) });
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  app.get('/api/admin/auto-emails/:id/attachments/:aid', auth, requireRole(...BOTH), (req, res) => {
    try {
      const a = db.prepare('SELECT filename, mime, content FROM auto_email_attachments WHERE id = ? AND email_id = ?').get(Number(req.params.aid), Number(req.params.id));
      if (!a) return res.status(404).json({ error: 'Not found' });
      res.setHeader('Content-Type', a.mime || 'application/octet-stream');
      res.setHeader('Content-Disposition', 'attachment; filename="' + String(a.filename).replace(/"/g, '') + '"');
      res.send(a.content);
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  app.delete('/api/admin/auto-emails/:id/attachments/:aid', auth, requireRole('Admin'), (req, res) => {
    try {
      db.prepare('DELETE FROM auto_email_attachments WHERE id = ? AND email_id = ?').run(Number(req.params.aid), Number(req.params.id));
      res.json({ ok: true, attachments: attMeta(db, Number(req.params.id)) });
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  // Send one now (manual). force=true re-sends even if already sent this period.
  app.post('/api/admin/auto-emails/:id/send', auth, requireRole('Admin'), async (req, res) => {
    try {
      const def = getEmail(db, Number(req.params.id));
      if (!def) return res.status(404).json({ error: 'Not found' });
      const period = (req.body && req.body.period) || currentPeriod();
      const out = await sendOne(ctx, def, period, 'manual', who(req), { force: !!(req.body && req.body.force) });
      if (!out.ok) return res.status(400).json({ error: out.reason });
      res.json({ ok: true, name: def.name, to: def.to_addr, period });
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  // Send all enabled definitions for the current period that have not gone out yet.
  app.post('/api/admin/auto-emails/send-all', auth, requireRole('Admin'), async (req, res) => {
    try {
      const period = currentPeriod();
      const includeDisabled = !!(req.body && req.body.include_disabled);
      const results = [];
      for (const def of listEmails(db)) {
        if (!def.enabled && !includeDisabled) continue;
        const cur = db.prepare('SELECT status FROM auto_email_sends WHERE email_id = ? AND period = ?').get(def.id, period);
        if (cur && cur.status !== 'failed') { results.push({ id: def.id, name: def.name, skipped: true, status: cur.status }); continue; }
        const out = await sendOne(ctx, def, period, 'manual-all', who(req));
        results.push({ id: def.id, name: def.name, to: def.to_addr, ok: out.ok, error: out.ok ? null : out.reason });
      }
      res.json({ ok: true, period, results });
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  // Transport self-test: send a tiny confirmation email (default to the sending
  // mailbox) without touching any definition's send log.
  app.post('/api/admin/auto-emails/selftest', auth, requireRole('Admin'), async (req, res) => {
    try {
      const to = String((req.body && req.body.to) || 'jyun@banyanres.com').trim();
      if (!EMAIL_RE.test(to)) return res.status(400).json({ error: 'Invalid test recipient' });
      const transport = (req.body && req.body.transport) === 'resend' ? 'resend' : 'graph';
      const mailbox = String((req.body && req.body.mailbox) || 'jyun@banyanres.com').trim();
      const msg = {
        to: [to], cc: [], subject: 'CloudLedger Automatic Emails — transport test',
        html: bodyToHtml('This is a transport test from CloudLedger Automatic Emails.\n\nIf you received it, ' + transport + ' sending is working'
          + (transport === 'graph' ? ' from ' + mailbox : '') + '.', null),
        attachments: [],
      };
      const out = transport === 'graph' ? await graphSendMail(mailbox, msg) : await resendSend(ctx, 'CloudLedger', msg);
      if (!out.ok) return res.status(400).json({ error: out.reason });
      res.json({ ok: true, to, transport, mailbox: transport === 'graph' ? mailbox : undefined });
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  // Email signature image (shared across all automatic emails).
  app.post('/api/admin/auto-emails/signature', auth, requireRole('Admin'), memUpload.single('file'), (req, res) => {
    try {
      const f = req.file;
      if (!f) return res.status(400).json({ error: 'No file uploaded' });
      if (!/^image\//.test(f.mimetype || '')) return res.status(400).json({ error: 'Signature must be an image file' });
      db.prepare(`INSERT INTO auto_email_config (id, sig_filename, sig_mime, sig_image, updated_by, updated_at)
          VALUES (1, ?, ?, ?, ?, datetime('now'))
          ON CONFLICT(id) DO UPDATE SET sig_filename=excluded.sig_filename, sig_mime=excluded.sig_mime, sig_image=excluded.sig_image, updated_by=excluded.updated_by, updated_at=datetime('now')`)
        .run(f.originalname, f.mimetype, f.buffer, who(req));
      const sig = signatureImage(db);
      res.json({ ok: true, signature: { present: true, source: sig.source, filename: sig.filename, data_uri: 'data:' + sig.mime + ';base64,' + sig.content.toString('base64') } });
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  // Remove the uploaded signature (revert to the built-in default, if any).
  app.delete('/api/admin/auto-emails/signature', auth, requireRole('Admin'), (req, res) => {
    try {
      db.prepare('DELETE FROM auto_email_config WHERE id = 1').run();
      const sig = signatureImage(db);
      res.json({ ok: true, signature: sig ? { present: true, source: sig.source, filename: sig.filename, data_uri: 'data:' + sig.mime + ';base64,' + sig.content.toString('base64') } : { present: false } });
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  startScheduler(ctx);
}

module.exports = { registerAutoEmailRoutes, renderTokens, bodyToHtml, _tick: tick };
