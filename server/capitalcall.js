// ═══════════════════════════════════════════════════════════════════════════
// Capital Calls — CLRF workpaper (County Line Rail Fund I, LP)
//
// Lets the user enter a total capital-call amount for the fund. CloudLedger
// allocates it across the fund's investors pro-rata (by committed capital, or by
// remaining uncalled) and builds an auditable capital-call calculation that
// exports to Excel showing, per investor, Commitment / Called to Date / Uncalled
// / this call / remaining uncalled. Once the user approves and supplies the
// notice wording, CloudLedger renders an individual capital-call notice PDF for
// each investor — on the fund's letterhead with the County Line Rail logo, in the
// exact format of the fund administrator's notices — bundled as a ZIP (or one at
// a time). Optionally the call can be "applied", rolling each investor's
// this-call amount into their called-to-date on investor_commitments.
//
// Data is informational only; nothing posts to the GL. Investor commitments come
// from the investor_commitments table (class-tagged, kind='investor').
//
// Routes are Accountant-accessible (requireRole('Admin','Accountant')).
// No third-party services: Excel via ExcelJS, PDF via pdf-lib, ZIP via JSZip.
// ═══════════════════════════════════════════════════════════════════════════
const path = require('path');
const fs = require('fs');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');
const { PDFDocument, StandardFonts, rgb } = require('pdf-lib');

const DEFAULT_LOGO = path.join(__dirname, 'assets', 'county-line-rail-logo.jpg');
const CUSTOM_LOGO_BASENAME = 'capitalcall_logo';

// ── schema (self-contained; informational, never posts to GL) ────────────────
function ensureSchema(db) {
  db.exec(`
    CREATE TABLE IF NOT EXISTS capital_calls (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      entity_id INTEGER NOT NULL REFERENCES entities(id) ON DELETE CASCADE,
      call_number INTEGER,
      call_date TEXT,
      due_date TEXT,
      total_amount REAL NOT NULL DEFAULT 0,
      basis TEXT NOT NULL DEFAULT 'commitment',
      purpose TEXT,
      notice_config TEXT NOT NULL DEFAULT '{}',
      status TEXT NOT NULL DEFAULT 'draft',
      applied INTEGER NOT NULL DEFAULT 0,
      created_at TEXT, updated_at TEXT,
      created_by INTEGER, created_by_name TEXT
    );
    CREATE INDEX IF NOT EXISTS idx_capcall_entity ON capital_calls(entity_id);
    CREATE TABLE IF NOT EXISTS capital_call_lines (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      call_id INTEGER NOT NULL REFERENCES capital_calls(id) ON DELETE CASCADE,
      class_id INTEGER,
      investor TEXT NOT NULL,
      commitment_amount REAL NOT NULL DEFAULT 0,
      called_to_date REAL NOT NULL DEFAULT 0,
      this_call REAL NOT NULL DEFAULT 0,
      sort_order INTEGER DEFAULT 0
    );
    CREATE INDEX IF NOT EXISTS idx_capcall_lines_call ON capital_call_lines(call_id);
    -- Per-investor email contacts (reused across calls), keyed by investor class.
    CREATE TABLE IF NOT EXISTS capcall_investor_contacts (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      entity_id INTEGER NOT NULL,
      class_id INTEGER NOT NULL,
      email TEXT,
      cc_email TEXT,
      contact_name TEXT,
      updated_at TEXT,
      UNIQUE(entity_id, class_id)
    );
    -- Per-fund send settings (sending mailbox + test recipients).
    CREATE TABLE IF NOT EXISTS capcall_settings (
      entity_id INTEGER PRIMARY KEY,
      from_mailbox TEXT,
      from_name TEXT,
      test_recipients TEXT,
      updated_at TEXT
    );
    CREATE TABLE IF NOT EXISTS capcall_scheduled_sends (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      entity_id INTEGER NOT NULL,
      call_id INTEGER NOT NULL,
      class_ids TEXT,
      cc_all TEXT,
      send_at TEXT NOT NULL,
      status TEXT NOT NULL DEFAULT 'pending',
      result TEXT,
      created_at TEXT,
      created_by_name TEXT,
      ran_at TEXT
    );
  `);
  // Per-line email send status (added if the columns don't exist yet).
  for (const col of ['email_status TEXT', 'email_to TEXT', 'email_cc TEXT', 'email_sent_at TEXT', 'email_error TEXT']) {
    try { db.exec('ALTER TABLE capital_call_lines ADD COLUMN ' + col); } catch (e) { /* column already exists */ }
  }
  // Second use-of-funds wording, used for rollover investors (added if missing).
  try { db.exec('ALTER TABLE capital_calls ADD COLUMN purpose_rollover TEXT'); } catch (e) { /* column already exists */ }
  // Explicit per-investor rollover flag (added if missing).
  try { db.exec('ALTER TABLE capcall_investor_contacts ADD COLUMN is_rollover INTEGER'); } catch (e) { /* column already exists */ }
}

// ── helpers ──────────────────────────────────────────────────────────────────
const round2 = (n) => Math.round((Number(n) || 0) * 100) / 100;

function safeName(s) {
  return String(s || '').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
}

// Parse a YYYY-MM-DD (or ISO) date as a calendar date and format as "September 27, 2024".
function formatLongDate(s) {
  if (!s) return '';
  const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})/);
  let y, mo, d;
  if (m) { y = +m[1]; mo = +m[2]; d = +m[3]; }
  else { const dt = new Date(s); if (isNaN(dt)) return String(s); y = dt.getFullYear(); mo = dt.getMonth() + 1; d = dt.getDate(); }
  const MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];
  return MONTHS[mo - 1] + ' ' + d + ', ' + y;
}

const fmtMoney = (n) => '$' + (Number(n) || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

// Contribution (contributed-capital) GL accounts for the fund. Called-to-date is
// the net balance of these accounts per investor class (calls net of returns of
// capital) — the SAME figure the PCAP reports as "contributed capital", so the
// calc's Uncalled ties to PCAP's "unfunded". This is the GL source of truth; the
// investor_commitments.called_amount field is informational and not maintained.
const CONTRIB_ACCTS = ['30100', '301100', '301200', '301300', '301800'];

// Called-to-date for every investor class in one query: net credit balance of the
// contribution accounts (credit − debit; equity accounts), as of `asOf`
// (YYYY-MM-DD) or through all posted entries when asOf is falsy. -> { class_id: amt }.
function calledToDateMap(db, eid, asOf) {
  const ph = CONTRIB_ACCTS.map(() => '?').join(',');
  const dateWhere = asOf ? ' AND je.date <= ?' : '';
  const args = [eid, ...CONTRIB_ACCTS];
  if (asOf) args.push(asOf);
  const rows = db.prepare(`
    SELECT jl.class_id AS class_id, SUM(jl.credit) - SUM(jl.debit) AS bal
    FROM journal_lines jl JOIN journal_entries je ON jl.entry_id = je.id
    WHERE je.entity_id = ? AND jl.account_code IN (${ph})${dateWhere}
    GROUP BY jl.class_id
  `).all(...args);
  const map = {};
  for (const r of rows) if (r.class_id != null) map[r.class_id] = round2(r.bal);
  return map;
}

// Stored called-to-date: the called_amount recorded on investor_commitments.
// Used for funds that don't post contributions to the GL contribution accounts
// (e.g. CLR Silsbee), where contributed-to-date is maintained on the record.
function storedCalledMap(db, eid) {
  const rows = db.prepare('SELECT class_id, called_amount FROM investor_commitments WHERE entity_id = ?').all(eid);
  const map = {};
  for (const r of rows) if (r.class_id != null) map[r.class_id] = round2(r.called_amount || 0);
  return map;
}

// Choose the called-to-date source: the GL contribution accounts when the fund
// actually posts to them (CLRF), otherwise the stored called_amount (Silsbee,
// whose contributions aren't booked to those accounts).
function pickCalledMap(db, eid, asOf) {
  const gl = calledToDateMap(db, eid, asOf);
  const glTotal = Object.keys(gl).reduce((s, k) => s + Math.abs(gl[k]), 0);
  if (glTotal > 0.005) return gl;
  const stored = storedCalledMap(db, eid);
  const stTotal = Object.keys(stored).reduce((s, k) => s + Math.abs(stored[k]), 0);
  return stTotal > 0.005 ? stored : gl;
}

// Rollover investors: those who exchanged an existing CLIP or Silsbee interest
// for a fund interest (vs. new-money subscribers). This is an explicit, editable
// flag per investor class (capcall_investor_contacts.is_rollover = 1), seeded from
// the authoritative CLIP/Silsbee rollover subscription roster and maintained in
// the recipients table — NOT derived from the GL (opening capital at formation
// also covers new subscribers, so the GL over-counts). Returns a Set of class_id.
function rolloverClassSet(db, eid) {
  const set = new Set();
  for (const r of db.prepare('SELECT class_id FROM capcall_investor_contacts WHERE entity_id = ? AND is_rollover = 1').all(eid)) {
    if (r.class_id != null) set.add(Number(r.class_id));
  }
  return set;
}

// Pull the fund's investor commitments (the supporting data for the calc). Called-
// to-date comes from the GL contribution accounts (calledMap), not a stored field.
function loadInvestors(db, eid, calledMap) {
  const rollset = rolloverClassSet(db, eid);
  const rows = db.prepare(`
    SELECT ic.class_id, c.name AS investor, ic.commitment_amount
    FROM investor_commitments ic JOIN dim_classes c ON c.id = ic.class_id
    WHERE ic.entity_id = ? ORDER BY c.name
  `).all(eid);
  return rows.map(r => ({
    class_id: r.class_id,
    investor: r.investor,
    commitment_amount: round2(r.commitment_amount),
    called_to_date: round2((calledMap && calledMap[r.class_id]) || 0),
    is_rollover: rollset.has(Number(r.class_id)),
  }))
  // Drop transferred-out / non-member classes: zero commitment AND zero
  // contributed capital (e.g. Terminal Refrigerating & Warehousing Corp.,
  // whose interest was transferred to Palmatum HR Illiquid). They would take a
  // $0 allocation and generate an erroneous $0 notice, so they never belong on
  // a capital call. PCAP excludes them the same way.
  .filter(i => !(i.commitment_amount <= 0 && Math.abs(i.called_to_date) < 0.005));
}

// Penny-accurate pro-rata allocation. Weights by committed capital (default) or
// by remaining uncalled. Largest-remainder method so the per-investor amounts sum
// EXACTLY to the entered total (no rounding leakage).
function allocate(investors, total, basis) {
  const cents = Math.round((Number(total) || 0) * 100);
  const weights = investors.map(i => basis === 'uncalled'
    ? Math.max(round2(i.commitment_amount - i.called_to_date), 0)
    : Math.max(i.commitment_amount, 0));
  const totalW = weights.reduce((a, b) => a + b, 0);
  if (totalW <= 0 || cents === 0) return investors.map(() => 0);
  const raw = weights.map(w => (w / totalW) * cents);
  const floorC = raw.map(r => Math.floor(r));
  let allocated = floorC.reduce((a, b) => a + b, 0);
  let remainder = cents - allocated; // whole extra cents to hand out
  const order = raw.map((r, i) => ({ i, frac: r - Math.floor(r), w: weights[i] }))
    .sort((a, b) => (b.frac - a.frac) || (b.w - a.w));
  for (let k = 0; k < remainder && order.length; k++) floorC[order[k % order.length].i] += 1;
  return floorC.map(c => c / 100);
}

// Build the computed calc rows + totals for a given total/basis. Called-to-date is
// read from the GL contribution accounts as of `asOf` (or current when omitted).
function computeCalc(db, eid, total, basis, asOf) {
  const investors = loadInvestors(db, eid, pickCalledMap(db, eid, asOf));
  const alloc = allocate(investors, total, basis);
  const totalCommit = round2(investors.reduce((s, i) => s + i.commitment_amount, 0));
  const lines = investors.map((i, idx) => {
    const this_call = alloc[idx];
    const uncalled = round2(i.commitment_amount - i.called_to_date);
    return {
      class_id: i.class_id,
      investor: i.investor,
      commitment_amount: i.commitment_amount,
      called_to_date: i.called_to_date,
      uncalled_amount: uncalled,
      ownership_pct: totalCommit ? i.commitment_amount / totalCommit : 0,
      this_call,
      remaining_uncalled: round2(uncalled - this_call),
      is_rollover: !!i.is_rollover,
    };
  });
  const totals = {
    commitment_amount: totalCommit,
    called_to_date: round2(lines.reduce((s, l) => s + l.called_to_date, 0)),
    uncalled_amount: round2(lines.reduce((s, l) => s + l.uncalled_amount, 0)),
    this_call: round2(lines.reduce((s, l) => s + l.this_call, 0)),
    remaining_uncalled: round2(lines.reduce((s, l) => s + l.remaining_uncalled, 0)),
  };
  return { lines, totals, total_commitment: totalCommit };
}

// Default notice wording — reproduces the fund administrator's notice exactly.
// Placeholders: {fund} {due_date} {amount} {investor}.
function defaultNoticeConfig(fundName) {
  return {
    delivery: 'VIA ELECTRONIC DELIVERY',
    heading: '{fund} capital call due {due_date}',
    greeting: 'Dear {investor},',
    intro: 'Pursuant to Article IV of the {fund} limited partnership agreement, please be advised that the general partner, on behalf of the partnership, is calling a portion of your committed capital. This capital call is due {due_date}.\n\n{purpose}',
    amount_line: 'Your cash contribution to be submitted to the partnership for this capital call is {amount}.',
    remit_intro: 'Please remit payment by wire transfer in US Dollars by the close of business on {due_date} in accordance with the instructions provided below:',
    wire: [
      { label: 'Bank:', value: 'MapleMarkBank' },
      { label: 'Bank Address:', value: '4143 Maple Avenue, Suite 100 Dallas, TX 75219' },
      { label: 'Routing & transit:', value: '111026135' },
      { label: 'For credit of:', value: fundName || 'County Line Rail Fund I, LP' },
      { label: 'Beneficiary address:', value: '535 W 20th St Ste 250, Houston, TX 77008' },
      { label: 'Credit account:', value: '10033520' },
    ],
    contact: 'If you have any questions about this capital call, please do not hesitate to contact our CAO, Jimmy Yun at jyun@banyanres.com',
    signoff: 'Regards,',
  };
}

function mergeNoticeConfig(fundName, stored) {
  const d = defaultNoticeConfig(fundName);
  if (!stored || typeof stored !== 'object') return d;
  const out = { ...d, ...stored };
  if (!Array.isArray(out.wire) || !out.wire.length) out.wire = d.wire;
  return out;
}

function subst(tmpl, vars) {
  return String(tmpl == null ? '' : tmpl).replace(/\{(fund|due_date|amount|investor|purpose)\}/g, (_, k) => vars[k] != null ? vars[k] : '');
}

function resolveLogo(templatesDir) {
  if (templatesDir) {
    for (const ext of ['png', 'jpg', 'jpeg']) {
      const p = path.join(templatesDir, CUSTOM_LOGO_BASENAME + '.' + ext);
      if (fs.existsSync(p)) return p;
    }
  }
  return DEFAULT_LOGO;
}
function isPng(buf) { return buf && buf.length > 8 && buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4e && buf[3] === 0x47; }

// ── PDF notice builder (pdf-lib) ─────────────────────────────────────────────
// Renders one investor's capital-call notice, matching the fund administrator's
// format: centered logo, date, addressee + delivery, bold subject, body
// paragraphs, wire-instruction block, contact line and sign-off.
async function buildNoticePdf(logoBuf, cfg, vars) {
  const pdf = await PDFDocument.create();
  const W = 612, H = 792;
  const L = 72, R = W - 72;
  const CW = R - L;
  const page = pdf.addPage([W, H]);
  const helv = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);
  const black = rgb(0, 0, 0);
  const size = 11, lh = 15.5;

  // Logo, centered near the top (small circular mark like the sample).
  let img;
  try { img = isPng(logoBuf) ? await pdf.embedPng(logoBuf) : await pdf.embedJpg(logoBuf); }
  catch { img = null; }
  let y = H - 50;
  if (img) {
    const logoW = 70;
    const logoH = logoW * (img.height / img.width);
    page.drawImage(img, { x: (W - logoW) / 2, y: y - logoH, width: logoW, height: logoH });
    y = y - logoH - 30;
  } else {
    y = H - 90;
  }

  const wrap = (font, fsize, text, maxW) => {
    const words = String(text == null ? '' : text).split(/\s+/).filter(Boolean);
    const lines = [];
    let cur = '';
    for (const w of words) {
      const test = cur ? cur + ' ' + w : w;
      if (font.widthOfTextAtSize(test, fsize) > maxW && cur) { lines.push(cur); cur = w; }
      else cur = test;
    }
    if (cur) lines.push(cur);
    return lines.length ? lines : [''];
  };
  const para = (text, font = helv, fsize = size, gapAfter = lh) => {
    for (const ln of wrap(font, fsize, text, CW)) {
      page.drawText(ln, { x: L, y, size: fsize, font, color: black });
      y -= lh;
    }
    y -= (gapAfter - lh);
  };
  const blank = (h = lh) => { y -= h; };

  // Amount line with the dollar figure in bold, wrapped across the two fonts.
  const amountLine = (text) => {
    const runs = [];
    const parts = String(text).split(/(\{amount\})/);
    for (const p of parts) {
      if (p === '{amount}') runs.push({ t: vars.amount, f: bold });
      else if (p) for (const w of p.split(/(\s+)/)) if (w) runs.push({ t: w, f: helv });
    }
    // Build word tokens that carry their font, then wrap.
    const tokens = [];
    for (const r of runs) {
      if (/^\s+$/.test(r.t)) { tokens.push({ t: ' ', f: r.f, space: true }); }
      else tokens.push({ t: r.t, f: r.f });
    }
    let lineTokens = [];
    const flush = () => {
      let x = L;
      for (const tk of lineTokens) {
        page.drawText(tk.t, { x, y, size, font: tk.f, color: black });
        x += tk.f.widthOfTextAtSize(tk.t, size);
      }
      y -= lh; lineTokens = [];
    };
    const widthOf = (toks) => toks.reduce((s, tk) => s + tk.f.widthOfTextAtSize(tk.t, size), 0);
    for (const tk of tokens) {
      const trial = lineTokens.concat([tk]);
      if (widthOf(trial) > CW && lineTokens.length) { flush(); if (!tk.space) lineTokens.push(tk); }
      else lineTokens.push(tk);
    }
    if (lineTokens.length) flush();
  };

  // Date
  para(formatLongDate(vars.call_date), helv, size, lh);
  blank();
  // Addressee + delivery
  page.drawText(vars.investor || '', { x: L, y, size, font: helv, color: black }); y -= lh;
  if (cfg.delivery) { page.drawText(cfg.delivery, { x: L, y, size, font: helv, color: black }); y -= lh; }
  blank();
  // Subject (bold)
  para(subst(cfg.heading, vars), bold, size, lh);
  blank();
  // Salutation — the informal "Addressed as" name in the body (falls back to the
  // legal name). The addressee block above keeps the full legal entity name.
  if (cfg.greeting) {
    para(subst(cfg.greeting, Object.assign({}, vars, { investor: vars.greeting_name || vars.investor })));
    blank();
  }
  // Intro — honor paragraph breaks: a blank line (\n\n) starts a new paragraph,
  // so the {purpose} use-of-funds wording renders as its own paragraph.
  subst(cfg.intro, vars).split(/\n[ \t]*\n/).forEach((p, idx, arr) => {
    if (p.trim()) para(p.trim());
    if (idx < arr.length - 1) blank();
  });
  blank();
  // Amount line (bold amount)
  amountLine(cfg.amount_line || '');
  blank();
  // Remit intro
  para(subst(cfg.remit_intro, vars));
  blank();
  // Wire block — label column + value column, aligned; values wrap under column.
  const labelW = 150;
  const valX = L + labelW;
  const valW = R - valX;
  for (const row of (cfg.wire || [])) {
    const vlines = wrap(helv, size, row.value, valW);
    page.drawText(String(row.label || ''), { x: L, y, size, font: helv, color: black });
    vlines.forEach((vl, idx) => {
      page.drawText(vl, { x: valX, y, size, font: helv, color: black });
      if (idx < vlines.length - 1) y -= lh;
    });
    y -= lh;
  }
  blank();
  // Contact (honor paragraph breaks, like the intro)
  subst(cfg.contact, vars).split(/\n[ \t]*\n/).forEach((p, idx, arr) => {
    if (p.trim()) para(p.trim());
    if (idx < arr.length - 1) blank();
  });
  blank();
  // Sign-off
  page.drawText(cfg.signoff || 'Regards,', { x: L, y, size, font: helv, color: black });

  return Buffer.from(await pdf.save());
}

// ── Excel calc builder (ExcelJS) ─────────────────────────────────────────────
// Auditable: derived columns (Uncalled, Ownership %, Remaining) and all column
// totals are live Excel formulas; the per-investor allocation ties to the entered
// total by construction (shown in a tie-out check). Columns are sized wide enough
// that no value is cut off.
async function buildCalcWorkbook(fundName, call, calc) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'CloudLedger';
  const ws = wb.addWorksheet('Capital Call');
  const NAVY = 'FF2B3A55', GOLD = 'FFC9A227', LIGHT = 'FFF2F4F7';
  const money = '#,##0.00;(#,##0.00)';
  const pct = '0.0000%';

  const nf = (c) => { c.numFmt = money; };
  const bld = (c) => { c.font = { bold: true }; };

  ws.columns = [
    { key: 'investor', width: 42 },
    { key: 'commit', width: 20 },
    { key: 'called', width: 20 },
    { key: 'uncalled', width: 20 },
    { key: 'own', width: 14 },
    { key: 'thiscall', width: 20 },
    { key: 'remain', width: 20 },
  ];

  // Title block
  ws.mergeCells('A1:G1');
  const t1 = ws.getCell('A1');
  t1.value = fundName + ' — Capital Call';
  t1.font = { bold: true, size: 15, color: { argb: NAVY } };
  ws.getRow(1).height = 22;

  ws.mergeCells('A2:G2');
  const sub = ws.getCell('A2');
  const parts = [];
  if (call.call_number) parts.push('Call #' + call.call_number);
  if (call.call_date) parts.push('Notice date ' + formatLongDate(call.call_date));
  if (call.due_date) parts.push('Due ' + formatLongDate(call.due_date));
  parts.push('Basis: pro-rata by ' + (call.basis === 'uncalled' ? 'remaining uncalled' : 'committed capital'));
  sub.value = parts.join('   •   ');
  sub.font = { size: 10, color: { argb: 'FF64748B' } };

  // Input: total capital call
  ws.getCell('A4').value = 'Total Capital Call';
  bld(ws.getCell('A4'));
  const totalCell = ws.getCell('B4');
  totalCell.value = round2(call.total_amount);
  nf(totalCell); totalCell.font = { bold: true, size: 12, color: { argb: NAVY } };

  // Header row
  const HR = 6;
  const headers = ['Investor', 'Commitment', 'Called to Date', 'Uncalled', 'Ownership %', 'This Capital Call', 'Remaining Uncalled'];
  const hr = ws.getRow(HR);
  headers.forEach((h, i) => {
    const c = hr.getCell(i + 1);
    c.value = h;
    c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
    c.alignment = { vertical: 'middle', horizontal: i === 0 ? 'left' : 'right', wrapText: true };
    c.border = { bottom: { style: 'thin', color: { argb: GOLD } } };
  });
  hr.height = 28;

  const first = HR + 1;
  const lines = calc.lines;
  lines.forEach((l, idx) => {
    const r = first + idx;
    const row = ws.getRow(r);
    row.getCell(1).value = l.investor;
    row.getCell(2).value = l.commitment_amount; nf(row.getCell(2));
    row.getCell(3).value = l.called_to_date; nf(row.getCell(3));
    row.getCell(4).value = { formula: `B${r}-C${r}` }; nf(row.getCell(4));              // Uncalled
    row.getCell(6).value = l.this_call; nf(row.getCell(6));                             // This Call (ties to total)
    row.getCell(7).value = { formula: `D${r}-F${r}` }; nf(row.getCell(7));              // Remaining uncalled
    if (idx % 2 === 1) for (let c = 1; c <= 7; c++) row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: LIGHT } };
  });
  const last = first + lines.length - 1;
  // Ownership % as a formula tied to the commitment total (set after total row known).

  // Totals row
  const TR = last + 1;
  const tr = ws.getRow(TR);
  tr.getCell(1).value = 'Total'; bld(tr.getCell(1));
  tr.getCell(2).value = { formula: `SUM(B${first}:B${last})` }; nf(tr.getCell(2)); bld(tr.getCell(2));
  tr.getCell(3).value = { formula: `SUM(C${first}:C${last})` }; nf(tr.getCell(3)); bld(tr.getCell(3));
  tr.getCell(4).value = { formula: `SUM(D${first}:D${last})` }; nf(tr.getCell(4)); bld(tr.getCell(4));
  tr.getCell(5).value = { formula: `SUM(E${first}:E${last})` }; tr.getCell(5).numFmt = pct; bld(tr.getCell(5));
  tr.getCell(6).value = { formula: `SUM(F${first}:F${last})` }; nf(tr.getCell(6)); bld(tr.getCell(6));
  tr.getCell(7).value = { formula: `SUM(G${first}:G${last})` }; nf(tr.getCell(7)); bld(tr.getCell(7));
  for (let c = 1; c <= 7; c++) tr.getCell(c).border = { top: { style: 'thin', color: { argb: NAVY } }, bottom: { style: 'double', color: { argb: NAVY } } };

  // Ownership % formulas now that the commitment total cell (B<TR>) is known.
  lines.forEach((l, idx) => {
    const r = first + idx;
    const c = ws.getRow(r).getCell(5);
    c.value = { formula: `IF($B$${TR}=0,0,B${r}/$B$${TR})` };
    c.numFmt = pct;
    if (idx % 2 === 1) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: LIGHT } };
  });

  // Tie-out check: entered total vs. sum of this-call amounts.
  const CK = TR + 2;
  ws.getCell(`A${CK}`).value = 'Tie-out: entered total − allocated';
  ws.getCell(`A${CK}`).font = { italic: true, color: { argb: 'FF64748B' } };
  const ck = ws.getCell(`B${CK}`);
  ck.value = { formula: `B4-F${TR}` };
  nf(ck);
  ck.font = { italic: true, color: { argb: 'FF64748B' } };

  // Right-align numeric columns across the body.
  for (let r = first; r <= TR; r++) for (let c = 2; c <= 7; c++) ws.getRow(r).getCell(c).alignment = { horizontal: 'right' };

  const buf = await wb.xlsx.writeBuffer();
  return Buffer.from(buf);
}

// ── Microsoft Graph mailer (tenant-aware) ────────────────────────────────────
// County Line Rail notices are sent from Jake Rucker's mailbox (JRucker@clrail.com),
// which lives in the COUNTY LINE RAIL Microsoft 365 tenant — a different tenant
// from Banyan. So a clrail.com sender authenticates with the County Line Rail app
// registration (CLR_MS_* env), while any banyanres.com sender uses the Banyan app
// (MS_*). Both are app-only (client-credentials) and each is scoped by an Entra
// Application Access Policy to just its allowed mailbox(es).
const CLR_DEFAULT_TENANT = 'b4a1c01e-9c28-48d5-9fb2-2e1145985d8f';
const CLR_DEFAULT_CLIENT = '3af4f20b-6e1c-497b-a56d-83c230a08479';

// Pick the Graph app credentials for a given sending mailbox by its domain.
function graphCredsForMailbox(mailbox) {
  const m = String(mailbox || '').toLowerCase();
  if (m.endsWith('@clrail.com')) {
    return {
      tenant: process.env.CLR_MS_TENANT_ID || CLR_DEFAULT_TENANT,
      client: process.env.CLR_MS_CLIENT_ID || CLR_DEFAULT_CLIENT,
      secret: process.env.CLR_MS_CLIENT_SECRET,
      label: 'County Line Rail',
      secretVar: 'CLR_MS_CLIENT_SECRET',
    };
  }
  return {
    tenant: process.env.MS_TENANT_ID,
    client: process.env.MS_CLIENT_ID,
    secret: process.env.MS_CLIENT_SECRET,
    label: 'Banyan',
    secretVar: 'MS_CLIENT_SECRET',
  };
}
function graphConfiguredForMailbox(mailbox) {
  const c = graphCredsForMailbox(mailbox);
  return !!(c.tenant && c.client && c.secret);
}
// App-only token from the mailbox's own tenant (client-credentials flow).
async function graphToken(creds) {
  if (!(creds && creds.tenant && creds.client && creds.secret)) return null;
  const url = 'https://login.microsoftonline.com/' + encodeURIComponent(creds.tenant) + '/oauth2/v2.0/token';
  const body = new URLSearchParams({
    client_id: creds.client,
    client_secret: creds.secret,
    scope: 'https://graph.microsoft.com/.default',
    grant_type: 'client_credentials',
  });
  const r = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body });
  if (!r.ok) throw new Error('Graph token ' + r.status + ': ' + (await r.text()).slice(0, 200));
  const j = await r.json();
  return j.access_token;
}
// Send one message as `mailbox` via Graph, with optional PDF attachments.
// attachments: [{ filename, buffer }]. Saves a copy to the mailbox's Sent Items.
async function graphSendMail(mailbox, { to, cc, subject, html, attachments }) {
  const creds = graphCredsForMailbox(mailbox);
  if (!creds.secret) return { ok: false, reason: creds.label + ' email is not configured yet — set ' + creds.secretVar + ' (and the matching tenant/client IDs) in the CloudLedger environment.' };
  let token;
  try { token = await graphToken(creds); } catch (e) { return { ok: false, reason: e.message }; }
  if (!token) return { ok: false, reason: creds.label + ' email is not configured.' };
  // Accept an array, or a single/comma-or-semicolon/space-separated string, so a
  // stored cc_email holding several addresses fans out to multiple cc recipients.
  const addrs = (v) => (Array.isArray(v) ? v : String(v == null ? '' : v).split(/[\s,;]+/)).map(a => String(a).trim()).filter(Boolean).map(a => ({ emailAddress: { address: a } }));
  const message = {
    subject: subject || '',
    body: { contentType: 'HTML', content: html || '' },
    toRecipients: addrs(to),
    ccRecipients: addrs(cc),
  };
  if (attachments && attachments.length) {
    message.attachments = attachments.map(a => {
      const att = {
        '@odata.type': '#microsoft.graph.fileAttachment',
        name: a.filename,
        contentType: a.contentType || 'application/pdf',
        contentBytes: Buffer.from(a.buffer).toString('base64'),
      };
      if (a.contentId) { att.contentId = a.contentId; att.isInline = true; }
      return att;
    });
  }
  const url = 'https://graph.microsoft.com/v1.0/users/' + encodeURIComponent(mailbox) + '/sendMail';
  try {
    const r = await fetch(url, { method: 'POST', headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' }, body: JSON.stringify({ message, saveToSentItems: true }) });
    if (r.status === 202) return { ok: true };
    return { ok: false, reason: 'Graph sendMail ' + r.status + ': ' + (await r.text()).slice(0, 300) };
  } catch (e) { return { ok: false, reason: e.message }; }
}

// HTML cover note that carries the notice PDF. The PDF is the authoritative
// notice; this is a short, plain accompanying message.
// Renders the full capital-call notice (same wording as the PDF) in the email
// body: delivery, date, addressee, subject, intro + use-of-funds, amount,
// remittance, wire instructions, contact and sign-off. The PDF is still attached
// as the authoritative copy.
function noticeEmailHtml(cfg, vars, signer, isTest) {
  cfg = cfg || {};
  const esc = (s) => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const S = (t) => esc(subst(t || '', vars));
  const introParas = subst(cfg.intro || '', vars).split(/\n[ \t]*\n/).filter((p) => p.trim()).map((p) => '<p>' + esc(p.trim()) + '</p>').join('');
  const amt = esc(vars.amount || '');
  const amountLine = S(cfg.amount_line).replace(amt, '<strong>' + amt + '</strong>');
  // Email body opens at the greeting — the letterhead block (delivery line, date,
  // addressee and subject heading) stays on the attached PDF, not in the email.
  return '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#111;line-height:1.5;max-width:640px;">'
    + (cfg.greeting ? '<p>' + esc(subst(cfg.greeting, Object.assign({}, vars, { investor: vars.greeting_name || vars.investor }))) + '</p>' : '')
    + introParas
    + '<p>' + amountLine + '</p>'
    + subst(cfg.contact || '', vars).split(/\n[ \t]*\n/).filter((p) => p.trim()).map((p) => '<p>' + esc(p.trim()) + '</p>').join('')
    + '<p style="margin-top:16px;margin-bottom:10px;">' + esc(cfg.signoff || 'Regards,') + '</p>'
    + '<table border="0" cellspacing="0" cellpadding="0" width="600" style="width:600px;border-collapse:collapse;"><tr><td style="padding:0;"><table border="0" cellspacing="0" cellpadding="0" style="border-collapse:collapse;"><tr><td valign="top" style="padding:0 10px 0 0;"><a href="https://img.newoldstamp.com/r/580526/p" target="_blank"><img border="0" width="68" height="86" style="width:68px;height:86px;display:block;" src="cid:siglogo" alt="County Line Rail"></a></td><td valign="top" style="border-left:1px solid #0F3471;padding:0 0 0 10px;"><table border="0" cellspacing="0" cellpadding="0" style="border-collapse:collapse;"><tr><td style="padding:0;line-height:15px;"><b><span style="font-size:9pt;font-family:Verdana,Arial,sans-serif;color:#2B2B2B;">Jake Rucker</span></b></td></tr><tr><td style="padding:0;line-height:14px;"><span style="font-size:8.5pt;font-family:Verdana,Arial,sans-serif;color:#2B2B2B;">Vice President of Real Estate</span></td></tr><tr><td style="padding:10px 0 0 0;line-height:14px;"><a href="tel:8056202409" style="text-decoration:none;"><span style="font-size:8.5pt;font-family:Verdana,Arial,sans-serif;color:#2B2B2B;">M: 805.620.2409</span></a></td></tr><tr><td style="padding:0;line-height:14px;"><span style="font-size:8.5pt;font-family:Verdana,Arial,sans-serif;color:#2B2B2B;">2381 Rosecrans Ave Suite 425, El Segundo, CA 90245</span></td></tr><tr><td style="padding:0;line-height:14px;"><a href="https://clrail.com" target="_blank" style="text-decoration:none;"><span style="font-size:8.5pt;font-family:Verdana,Arial,sans-serif;color:#2B2B2B;">clrail.com</span></a></td></tr><tr><td style="padding:10px 0 0 0;"><a href="https://img.newoldstamp.com/r/580526/linkedin" target="_blank"><img border="0" width="18" height="18" style="width:18px;height:18px;display:block;" src="cid:siglinkedin" alt="LinkedIn"></a></td></tr></table></td></tr></table></td></tr><tr><td style="padding:10px 0 0 0;"><img border="0" width="350" height="1" style="width:350px;height:1px;display:block;" src="cid:sigbanner" alt=""></td></tr><tr><td style="padding:10px 0 0 0;"><span style="font-size:7.5pt;font-family:Verdana,Arial,sans-serif;color:#7D7979;">IMPORTANT: This message is confidential. It may also be privileged or otherwise protected by work product immunity or other legal rules. If you have received it by mistake, please let us know by e-mail reply and delete it from your system; you may not copy this message or disclose its contents to anyone. The integrity and security of this message cannot be guaranteed on the Internet.</span></td></tr></table>'
    + '</div>';
}

// ── routes ───────────────────────────────────────────────────────────────────
function registerCapitalCallRoutes(app, ctx) {
  const { db, auth, requireEntityAccess, requireRole } = ctx;
  const templatesDir = ctx.templatesDir;
  ensureSchema(db);

  const roles = requireRole('Admin', 'Accountant');
  const entAccess = requireEntityAccess ? requireEntityAccess() : (req, res, next) => next();

  const getEntity = (eid) => db.prepare('SELECT id, name, code FROM entities WHERE id = ?').get(eid);

  // Shared real-send used by the /send route and the scheduled-send worker.
  async function performRealSend(eid, id, opts) {
    opts = opts || {};
    const data = loadCall(eid, id);
    if (!data) return { error: 'Capital call not found' };
    if (!data.lines.length) return { error: 'This call has no investor lines.' };
    const settings = getSettings(eid);
    const fromMailbox = (opts.from_mailbox || settings.from_mailbox || DEFAULT_FROM_MAILBOX).trim();
    if (!graphConfiguredForMailbox(fromMailbox)) {
      const creds = graphCredsForMailbox(fromMailbox);
      return { error: creds.label + ' email is not configured.' };
    }
    const signer = settings.from_name || data.fund_name || 'County Line Rail Fund';
    const logoBuf = fs.readFileSync(resolveLogo(templatesDir));
    const sigImgs = [];
    for (const [cid, fn] of [['siglogo', 'sig-logo.png'], ['siglinkedin', 'sig-linkedin.png'], ['sigbanner', 'sig-banner.png']]) {
      try { sigImgs.push({ filename: fn, buffer: fs.readFileSync(path.join(__dirname, 'assets', fn)), contentType: 'image/png', contentId: cid }); } catch (e) {}
    }
    const dueLong = formatLongDate(data.call.due_date);
    const subject = (data.fund_name || 'Fund') + ' — Capital Call Notice' + (data.call.due_date ? ' (due ' + dueLong + ')' : '');
    const ccAll = (Array.isArray(opts.cc_all) ? opts.cc_all : (opts.cc_all ? [opts.cc_all] : [])).map((x) => String(x).trim()).filter(Boolean);
    const only = Array.isArray(opts.class_ids) && opts.class_ids.length ? new Set(opts.class_ids.map(Number)) : null;
    const contacts = {};
    for (const c of db.prepare('SELECT class_id, email, cc_email FROM capcall_investor_contacts WHERE entity_id = ?').all(eid)) contacts[c.class_id] = c;
    const now = new Date().toISOString();
    const updLine = db.prepare('UPDATE capital_call_lines SET email_status=?, email_to=?, email_cc=?, email_sent_at=?, email_error=? WHERE id=?');
    const results = [];
    for (const line of data.lines) {
      if (only && !only.has(Number(line.class_id))) continue;
      const c = contacts[line.class_id] || {};
      if (!c.email) {
        updLine.run('skipped', null, null, null, 'No email on file', line.id);
        results.push({ class_id: line.class_id, investor: line.investor, status: 'skipped', error: 'No email on file' });
        continue;
      }
      const vars = noticeVars(data, line);
      const pdf = await buildNoticePdf(logoBuf, data.notice_config, vars);
      const out = await graphSendMail(fromMailbox, {
        to: c.email, cc: [c.cc_email, ...ccAll].filter(Boolean).join(', ') || null,
        subject,
        html: noticeEmailHtml(data.notice_config, vars, signer, false),
        attachments: [{ filename: safeName((data.fund_name || 'Fund') + ' - Capital Call - ' + line.investor) + '.pdf', buffer: pdf }].concat(sigImgs),
      });
      const status = out.ok ? 'sent' : 'failed';
      updLine.run(status, c.email, [c.cc_email, ...ccAll].filter(Boolean).join(', ') || null, out.ok ? now : null, out.ok ? null : out.reason, line.id);
      results.push({ class_id: line.class_id, investor: line.investor, email: c.email, status, error: out.ok ? null : out.reason });
    }
    const sent = results.filter((r) => r.status === 'sent').length;
    const failed = results.filter((r) => r.status === 'failed').length;
    const skipped = results.filter((r) => r.status === 'skipped').length;
    if (sent > 0) db.prepare('UPDATE capital_calls SET status=?, updated_at=? WHERE id=?').run('sent', now, id);
    return { from: fromMailbox, sent, failed, skipped, results };
  }

  // Live calculation preview (no persistence). Drives the on-screen calc table.
  app.post('/api/entities/:eid/capital-calls/preview', auth, entAccess, roles, (req, res) => {
    const eid = req.params.eid;
    const total = Number(req.body.total_amount || 0);
    const basis = req.body.basis === 'uncalled' ? 'uncalled' : 'commitment';
    const calc = computeCalc(db, eid, total, basis);
    res.json({ entity_id: parseInt(eid), total_amount: round2(total), basis, ...calc });
  });

  // Export the calc straight from the preview (no need to save first). Registered
  // before the /:id route so Express matches this literal path, not :id.
  app.get('/api/entities/:eid/capital-calls/preview.xlsx', auth, entAccess, roles, async (req, res) => {
    try {
      const eid = parseInt(req.params.eid);
      const total = Number(req.query.total || 0);
      const basis = req.query.basis === 'uncalled' ? 'uncalled' : 'commitment';
      const calc = computeCalc(db, eid, total, basis, req.query.call_date || null);
      if (!calc.lines.length) return res.status(400).json({ error: 'This fund has no investor commitments to allocate against.' });
      const ent = getEntity(eid);
      const call = { call_number: null, call_date: req.query.call_date || null, due_date: req.query.due_date || null, total_amount: round2(total), basis };
      const buf = await buildCalcWorkbook((ent && ent.name) || 'Fund', call, { lines: calc.lines, totals: calc.totals });
      const fn = safeName(((ent && ent.name) || 'Fund') + ' - Capital Call' + (req.query.due_date ? ' ' + req.query.due_date : '') + ' - Calculation') + '.xlsx';
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader('Content-Disposition', 'attachment; filename="' + fn + '"');
      res.send(buf);
    } catch (e) { res.status(500).json({ error: e.message || 'Excel export failed' }); }
  });

  // List saved calls for the entity.
  app.get('/api/entities/:eid/capital-calls', auth, entAccess, roles, (req, res) => {
    const rows = db.prepare(`SELECT id, call_number, call_date, due_date, total_amount, basis, status, applied, purpose, created_at, created_by_name
      FROM capital_calls WHERE entity_id = ? ORDER BY COALESCE(call_date,'') DESC, id DESC`).all(req.params.eid);
    res.json({ calls: rows });
  });

  // Create & persist a call (snapshots the per-investor allocation).
  app.post('/api/entities/:eid/capital-calls', auth, entAccess, roles, (req, res) => {
    const eid = parseInt(req.params.eid);
    const b = req.body || {};
    const total = Number(b.total_amount || 0);
    if (!(total > 0)) return res.status(400).json({ error: 'Enter a total capital call amount greater than zero.' });
    const basis = b.basis === 'uncalled' ? 'uncalled' : 'commitment';
    const calc = computeCalc(db, eid, total, basis, b.call_date || null);
    if (!calc.lines.length) return res.status(400).json({ error: 'This fund has no investor commitments to allocate against. Add investor commitments first.' });
    const now = new Date().toISOString();
    const maxNo = db.prepare('SELECT MAX(call_number) AS n FROM capital_calls WHERE entity_id = ?').get(eid);
    const callNumber = Number.isFinite(b.call_number) ? b.call_number : ((maxNo && maxNo.n ? maxNo.n : 0) + 1);
    const ent = getEntity(eid);
    const noticeCfg = mergeNoticeConfig(ent && ent.name, b.notice_config);
    const info = db.prepare(`INSERT INTO capital_calls
      (entity_id, call_number, call_date, due_date, total_amount, basis, purpose, purpose_rollover, notice_config, status, applied, created_at, updated_at, created_by, created_by_name)
      VALUES (?,?,?,?,?,?,?,?,?,?,0,?,?,?,?)`).run(
      eid, callNumber, b.call_date || null, b.due_date || null, round2(total), basis,
      b.purpose || null, b.purpose_rollover || null, JSON.stringify(noticeCfg), b.status || 'draft', now, now,
      (req.user && req.user.id) || null, (req.user && req.user.name) || null);
    const callId = info.lastInsertRowid;
    const ins = db.prepare(`INSERT INTO capital_call_lines (call_id, class_id, investor, commitment_amount, called_to_date, this_call, sort_order) VALUES (?,?,?,?,?,?,?)`);
    const tx = db.transaction(() => { calc.lines.forEach((l, i) => ins.run(callId, l.class_id, l.investor, l.commitment_amount, l.called_to_date, l.this_call, i)); });
    tx();
    res.json({ id: callId, call_number: callNumber });
  });

  // Load a saved call with its snapshotted lines (recomputed derived columns).
  function loadCall(eid, id) {
    const call = db.prepare('SELECT * FROM capital_calls WHERE id = ? AND entity_id = ?').get(id, eid);
    if (!call) return null;
    const rawLines = db.prepare('SELECT * FROM capital_call_lines WHERE call_id = ? ORDER BY sort_order, id').all(id);
    const rollset = rolloverClassSet(db, eid);
    const contactName = {};
    for (const c of db.prepare('SELECT class_id, contact_name FROM capcall_investor_contacts WHERE entity_id = ?').all(eid)) contactName[c.class_id] = c.contact_name;
    const totalCommit = round2(rawLines.reduce((s, l) => s + l.commitment_amount, 0));
    const lines = rawLines.map(l => {
      const uncalled = round2(l.commitment_amount - l.called_to_date);
      return {
        id: l.id, class_id: l.class_id, investor: l.investor,
        contact_name: (contactName[l.class_id] || '').trim() || null,
        commitment_amount: round2(l.commitment_amount), called_to_date: round2(l.called_to_date),
        uncalled_amount: uncalled, ownership_pct: totalCommit ? l.commitment_amount / totalCommit : 0,
        this_call: round2(l.this_call), remaining_uncalled: round2(uncalled - l.this_call),
        is_rollover: rollset.has(Number(l.class_id)),
        email_status: l.email_status || null, email_to: l.email_to || null,
        email_sent_at: l.email_sent_at || null, email_error: l.email_error || null,
      };
    });
    const totals = {
      commitment_amount: totalCommit,
      called_to_date: round2(lines.reduce((s, l) => s + l.called_to_date, 0)),
      uncalled_amount: round2(lines.reduce((s, l) => s + l.uncalled_amount, 0)),
      this_call: round2(lines.reduce((s, l) => s + l.this_call, 0)),
      remaining_uncalled: round2(lines.reduce((s, l) => s + l.remaining_uncalled, 0)),
    };
    let notice_config; try { notice_config = JSON.parse(call.notice_config || '{}'); } catch { notice_config = {}; }
    const ent = getEntity(eid);
    return { call, lines, totals, total_commitment: totalCommit, notice_config: mergeNoticeConfig(ent && ent.name, notice_config), fund_name: ent && ent.name };
  }

  app.get('/api/entities/:eid/capital-calls/:id', auth, entAccess, roles, (req, res) => {
    const data = loadCall(parseInt(req.params.eid), parseInt(req.params.id));
    if (!data) return res.status(404).json({ error: 'Capital call not found' });
    res.json(data);
  });

  // Update a call. Changing amount/basis re-snapshots the allocation.
  app.patch('/api/entities/:eid/capital-calls/:id', auth, entAccess, roles, (req, res) => {
    const eid = parseInt(req.params.eid), id = parseInt(req.params.id);
    const call = db.prepare('SELECT * FROM capital_calls WHERE id = ? AND entity_id = ?').get(id, eid);
    if (!call) return res.status(404).json({ error: 'Capital call not found' });
    const b = req.body || {};
    const now = new Date().toISOString();
    const ent = getEntity(eid);
    const total = b.total_amount !== undefined ? Number(b.total_amount) : call.total_amount;
    const basis = b.basis !== undefined ? (b.basis === 'uncalled' ? 'uncalled' : 'commitment') : call.basis;
    const reallocate = (b.total_amount !== undefined && Number(b.total_amount) !== call.total_amount) || (b.basis !== undefined && basis !== call.basis);
    let noticeCfg = call.notice_config;
    if (b.notice_config !== undefined) noticeCfg = JSON.stringify(mergeNoticeConfig(ent && ent.name, b.notice_config));
    db.prepare(`UPDATE capital_calls SET call_number=?, call_date=?, due_date=?, total_amount=?, basis=?, purpose=?, purpose_rollover=?, notice_config=?, status=?, updated_at=? WHERE id=? AND entity_id=?`).run(
      b.call_number !== undefined ? b.call_number : call.call_number,
      b.call_date !== undefined ? (b.call_date || null) : call.call_date,
      b.due_date !== undefined ? (b.due_date || null) : call.due_date,
      round2(total), basis,
      b.purpose !== undefined ? (b.purpose || null) : call.purpose,
      b.purpose_rollover !== undefined ? (b.purpose_rollover || null) : call.purpose_rollover,
      noticeCfg,
      b.status !== undefined ? b.status : call.status,
      now, id, eid);
    if (reallocate) {
      const calc = computeCalc(db, eid, total, basis, (b.call_date !== undefined ? b.call_date : call.call_date) || null);
      db.prepare('DELETE FROM capital_call_lines WHERE call_id = ?').run(id);
      const ins = db.prepare(`INSERT INTO capital_call_lines (call_id, class_id, investor, commitment_amount, called_to_date, this_call, sort_order) VALUES (?,?,?,?,?,?,?)`);
      const tx = db.transaction(() => { calc.lines.forEach((l, i) => ins.run(id, l.class_id, l.investor, l.commitment_amount, l.called_to_date, l.this_call, i)); });
      tx();
    }
    res.json({ success: true, reallocated: reallocate });
  });

  app.delete('/api/entities/:eid/capital-calls/:id', auth, entAccess, roles, (req, res) => {
    db.prepare('DELETE FROM capital_calls WHERE id = ? AND entity_id = ?').run(req.params.id, req.params.eid);
    res.json({ success: true });
  });

  // Apply the call: roll each investor's this-call into called-to-date on
  // investor_commitments (one-way; guarded so it only applies once).
  app.post('/api/entities/:eid/capital-calls/:id/apply', auth, entAccess, roles, (req, res) => {
    const eid = parseInt(req.params.eid), id = parseInt(req.params.id);
    const call = db.prepare('SELECT * FROM capital_calls WHERE id = ? AND entity_id = ?').get(id, eid);
    if (!call) return res.status(404).json({ error: 'Capital call not found' });
    if (call.applied) return res.status(409).json({ error: 'This capital call has already been applied to called-to-date.' });
    const lines = db.prepare('SELECT * FROM capital_call_lines WHERE call_id = ?').all(id);
    const now = new Date().toISOString();
    const upd = db.prepare('UPDATE investor_commitments SET called_amount = called_amount + ?, updated_at = ? WHERE entity_id = ? AND class_id = ?');
    const tx = db.transaction(() => {
      for (const l of lines) if (l.class_id) upd.run(l.this_call, now, eid, l.class_id);
      db.prepare('UPDATE capital_calls SET applied = 1, status = ?, updated_at = ? WHERE id = ?').run('applied', now, id);
    });
    tx();
    res.json({ success: true });
  });

  // Excel export of the calc.
  app.get('/api/entities/:eid/capital-calls/:id/calc.xlsx', auth, entAccess, roles, async (req, res) => {
    try {
      const data = loadCall(parseInt(req.params.eid), parseInt(req.params.id));
      if (!data) return res.status(404).json({ error: 'Capital call not found' });
      const buf = await buildCalcWorkbook(data.fund_name || 'Fund', data.call, { lines: data.lines, totals: data.totals });
      const fn = safeName((data.fund_name || 'Fund') + ' - Capital Call' + (data.call.due_date ? ' ' + data.call.due_date : '') + ' - Calculation') + '.xlsx';
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader('Content-Disposition', 'attachment; filename="' + fn + '"');
      res.send(buf);
    } catch (e) { res.status(500).json({ error: e.message || 'Excel export failed' }); }
  });

  function noticeVars(data, line) {
    // The use-of-funds sentence that fills {purpose} in the notice intro. Rollover
    // investors get the rollover wording when it's provided; everyone else (and
    // rollover investors, if that box is left blank) gets the standard wording.
    // Falls back to the default sentence when both boxes are empty.
    const pGen = (data.call.purpose && String(data.call.purpose).trim()) || '';
    const pRoll = (data.call.purpose_rollover && String(data.call.purpose_rollover).trim()) || '';
    const chosen = (line.is_rollover ? (pRoll || pGen) : pGen)
      || 'The funds from this contribution will be used to make investments and pay partnership expenses.';
    return {
      fund: data.fund_name || '',
      // Addressee block uses the full legal entity name. The informal "Addressed
      // as" name (when set) is used only for the body salutation ("Dear ___,"),
      // via greeting_name — it falls back to the legal name when none is set.
      investor: line.investor,
      greeting_name: (line.contact_name && String(line.contact_name).trim()) ? String(line.contact_name).trim() : line.investor,
      amount: fmtMoney(line.this_call),
      call_date: data.call.call_date,
      due_date: formatLongDate(data.call.due_date),
      purpose: chosen,
    };
  }

  // One investor's notice PDF.
  app.get('/api/entities/:eid/capital-calls/:id/notices/:lineId.pdf', auth, entAccess, roles, async (req, res) => {
    try {
      const data = loadCall(parseInt(req.params.eid), parseInt(req.params.id));
      if (!data) return res.status(404).json({ error: 'Capital call not found' });
      const line = data.lines.find(l => l.id === parseInt(req.params.lineId));
      if (!line) return res.status(404).json({ error: 'Investor not found on this call' });
      const logoBuf = fs.readFileSync(resolveLogo(templatesDir));
      const pdfBuf = await buildNoticePdf(logoBuf, data.notice_config, noticeVars(data, line));
      const fn = safeName((data.fund_name || 'Fund') + ' - Capital Call - ' + line.investor) + '.pdf';
      res.setHeader('Content-Type', 'application/pdf');
      res.setHeader('Content-Disposition', 'attachment; filename="' + fn + '"');
      res.send(pdfBuf);
    } catch (e) { res.status(500).json({ error: e.message || 'Notice generation failed' }); }
  });

  // All investor notices, one PDF each, bundled as a ZIP.
  app.get('/api/entities/:eid/capital-calls/:id/notices.zip', auth, entAccess, roles, async (req, res) => {
    try {
      const data = loadCall(parseInt(req.params.eid), parseInt(req.params.id));
      if (!data) return res.status(404).json({ error: 'Capital call not found' });
      if (!data.lines.length) return res.status(400).json({ error: 'This call has no investor lines.' });
      const logoBuf = fs.readFileSync(resolveLogo(templatesDir));
      const zip = new JSZip();
      const used = {};
      for (const line of data.lines) {
        const pdfBuf = await buildNoticePdf(logoBuf, data.notice_config, noticeVars(data, line));
        let base = safeName((data.fund_name || 'Fund') + ' - Capital Call - ' + line.investor) || 'Notice';
        if (used[base]) { base = base + ' (' + (++used[base]) + ')'; } else { used[base] = 1; }
        zip.file(base + '.pdf', pdfBuf);
      }
      const content = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
      const fn = safeName((data.fund_name || 'Fund') + ' - Capital Call' + (data.call.due_date ? ' ' + data.call.due_date : '') + ' - Notices') + '.zip';
      res.setHeader('Content-Type', 'application/zip');
      res.setHeader('Content-Disposition', 'attachment; filename="' + fn + '"');
      res.send(content);
    } catch (e) { res.status(500).json({ error: e.message || 'Notice bundle failed' }); }
  });

  // ── Email: settings, recipients, and sending ───────────────────────────────
  const DEFAULT_FROM_MAILBOX = 'JRucker@clrail.com';
  const splitEmails = (s) => String(s || '').split(/[\s,;]+/).map((x) => x.trim()).filter(Boolean);
  function getSettings(eid) {
    const row = db.prepare('SELECT * FROM capcall_settings WHERE entity_id = ?').get(eid) || {};
    return {
      from_mailbox: row.from_mailbox || DEFAULT_FROM_MAILBOX,
      from_name: row.from_name || '',
      test_recipients: row.test_recipients || '',
    };
  }

  app.get('/api/entities/:eid/capital-calls-settings', auth, entAccess, roles, (req, res) => {
    const eid = parseInt(req.params.eid);
    const s = getSettings(eid);
    const creds = graphCredsForMailbox(s.from_mailbox);
    const ent = getEntity(eid);
    // Prefill the notice wording from the most recent call (so edits carry forward),
    // falling back to the fund default. Lets the create form show the wording boxes.
    const last = db.prepare('SELECT notice_config FROM capital_calls WHERE entity_id = ? ORDER BY call_number DESC, id DESC LIMIT 1').get(eid);
    let stored = {}; try { stored = JSON.parse((last && last.notice_config) || '{}'); } catch { stored = {}; }
    const notice_config = mergeNoticeConfig(ent && ent.name, stored);
    res.json({ ...s, from_tenant: creds.label, graph_configured: graphConfiguredForMailbox(s.from_mailbox), notice_config });
  });
  app.put('/api/entities/:eid/capital-calls-settings', auth, entAccess, roles, (req, res) => {
    const eid = parseInt(req.params.eid);
    const b = req.body || {};
    const now = new Date().toISOString();
    db.prepare(`INSERT INTO capcall_settings (entity_id, from_mailbox, from_name, test_recipients, updated_at)
      VALUES (?,?,?,?,?)
      ON CONFLICT(entity_id) DO UPDATE SET from_mailbox=excluded.from_mailbox, from_name=excluded.from_name, test_recipients=excluded.test_recipients, updated_at=excluded.updated_at`)
      .run(eid, (b.from_mailbox || '').trim() || DEFAULT_FROM_MAILBOX, (b.from_name || '').trim() || null, (b.test_recipients || '').trim() || null, now);
    res.json({ success: true });
  });

  // Investor recipients: the fund's current investor list joined to stored emails.
  app.get('/api/entities/:eid/capital-calls-recipients', auth, entAccess, roles, (req, res) => {
    const eid = parseInt(req.params.eid);
    const investors = loadInvestors(db, eid, pickCalledMap(db, eid, null));
    const contacts = {};
    for (const c of db.prepare('SELECT class_id, email, cc_email, contact_name FROM capcall_investor_contacts WHERE entity_id = ?').all(eid)) contacts[c.class_id] = c;
    const rows = investors.map((i) => ({
      class_id: i.class_id, investor: i.investor, is_rollover: !!i.is_rollover,
      email: (contacts[i.class_id] && contacts[i.class_id].email) || '',
      cc_email: (contacts[i.class_id] && contacts[i.class_id].cc_email) || '',
      contact_name: (contacts[i.class_id] && contacts[i.class_id].contact_name) || '',
    }));
    res.json({ recipients: rows, missing: rows.filter((r) => !r.email).length });
  });
  app.put('/api/entities/:eid/capital-calls-recipients', auth, entAccess, roles, (req, res) => {
    const eid = parseInt(req.params.eid);
    const rows = Array.isArray(req.body.recipients) ? req.body.recipients : [];
    const now = new Date().toISOString();
    const up = db.prepare(`INSERT INTO capcall_investor_contacts (entity_id, class_id, email, cc_email, contact_name, is_rollover, updated_at)
      VALUES (?,?,?,?,?,?,?)
      ON CONFLICT(entity_id, class_id) DO UPDATE SET email=excluded.email, cc_email=excluded.cc_email, contact_name=excluded.contact_name, is_rollover=excluded.is_rollover, updated_at=excluded.updated_at`);
    const tx = db.transaction(() => {
      for (const r of rows) {
        if (r.class_id == null) continue;
        up.run(eid, r.class_id, (r.email || '').trim() || null, (r.cc_email || '').trim() || null, (r.contact_name || '').trim() || null, (r.is_rollover ? 1 : 0), now);
      }
    });
    tx();
    res.json({ success: true, saved: rows.length });
  });

  // Send notices: test mode (to internal reviewers) or a confirmed real send to
  // investors. App-only Graph; sends as the fund's mailbox (Jake's by default).
  app.post('/api/entities/:eid/capital-calls/:id/send', auth, entAccess, roles, async (req, res) => {
    try {
      const eid = parseInt(req.params.eid), id = parseInt(req.params.id);
      const data = loadCall(eid, id);
      if (!data) return res.status(404).json({ error: 'Capital call not found' });
      if (!data.lines.length) return res.status(400).json({ error: 'This call has no investor lines.' });
      const b = req.body || {};
      const settings = getSettings(eid);
      const fromMailbox = (b.from_mailbox || settings.from_mailbox || DEFAULT_FROM_MAILBOX).trim();
      if (!graphConfiguredForMailbox(fromMailbox)) {
        const creds = graphCredsForMailbox(fromMailbox);
        return res.status(400).json({ error: creds.label + ' email is not configured yet. Set ' + creds.secretVar + ' (and the matching tenant/client IDs) in the CloudLedger environment, then try again.' });
      }
      const signer = settings.from_name || data.fund_name || 'County Line Rail Fund';
      const logoBuf = fs.readFileSync(resolveLogo(templatesDir));
      // Jake's signature images, embedded inline (cid) so they display without the
      // recipient having to download external linked images.
      const sigImgs = [];
      for (const [cid, fn] of [['siglogo', 'sig-logo.png'], ['siglinkedin', 'sig-linkedin.png'], ['sigbanner', 'sig-banner.png']]) {
        try { sigImgs.push({ filename: fn, buffer: fs.readFileSync(path.join(__dirname, 'assets', fn)), contentType: 'image/png', contentId: cid }); } catch (e) { /* asset missing: skip */ }
      }
      const dueLong = formatLongDate(data.call.due_date);
      const subjectFor = (isTest) => (isTest ? '[TEST] ' : '') + (data.fund_name || 'Fund') + ' — Capital Call Notice' + (data.call.due_date ? ' (due ' + dueLong + ')' : '');

      // Test send — a single sample notice to the internal reviewers; never to investors.
      if (b.test) {
        const list = (Array.isArray(b.recipients) && b.recipients.length ? b.recipients : splitEmails(settings.test_recipients)).map((s) => String(s).trim()).filter(Boolean);
        if (!list.length) return res.status(400).json({ error: 'Add at least one test recipient (e.g. Jake, Ben, and you).' });
        // Sample a specific investor when asked (b.sample_class_id), else the first.
        const sample = (b.sample_class_id != null ? data.lines.find(l => Number(l.class_id) === Number(b.sample_class_id)) : null) || data.lines[0];
        const vars = noticeVars(data, sample);
        const pdf = await buildNoticePdf(logoBuf, data.notice_config, vars);
        const out = await graphSendMail(fromMailbox, {
          to: list,
          subject: subjectFor(true),
          html: noticeEmailHtml(data.notice_config, vars, signer, true),
          attachments: [{ filename: safeName((data.fund_name || 'Fund') + ' - Capital Call - ' + sample.investor) + '.pdf', buffer: pdf }].concat(sigImgs),
        });
        return res.json({ test: true, from: fromMailbox, to: list, ok: out.ok, error: out.ok ? null : out.reason });
      }

      // Real send — requires explicit confirmation from the user.
      if (!b.confirm) return res.status(400).json({ error: 'Confirmation required to send notices to investors.' });
      const outReal = await performRealSend(eid, id, { class_ids: b.class_ids, cc_all: b.cc_all, from_mailbox: b.from_mailbox });
      if (outReal && outReal.error) return res.status(400).json({ error: outReal.error });
      res.json(outReal);
    } catch (e) { res.status(500).json({ error: e.message || 'Send failed' }); }
  });

  // ── Scheduled sends: queue a confirmed send to fire later, server-side. ──
  app.post('/api/entities/:eid/capital-calls/:id/schedule-send', auth, entAccess, roles, (req, res) => {
    const eid = parseInt(req.params.eid), id = parseInt(req.params.id);
    const call = db.prepare('SELECT id FROM capital_calls WHERE id=? AND entity_id=?').get(id, eid);
    if (!call) return res.status(404).json({ error: 'Capital call not found' });
    const b = req.body || {};
    if (!b.send_at) return res.status(400).json({ error: 'send_at (ISO datetime) is required.' });
    const when = new Date(b.send_at);
    if (isNaN(when.getTime())) return res.status(400).json({ error: 'send_at is not a valid date.' });
    const now = new Date().toISOString();
    const info = db.prepare(`INSERT INTO capcall_scheduled_sends (entity_id, call_id, class_ids, cc_all, send_at, status, created_at, created_by_name) VALUES (?,?,?,?,?,'pending',?,?)`)
      .run(eid, id, JSON.stringify(Array.isArray(b.class_ids) ? b.class_ids : null), JSON.stringify(Array.isArray(b.cc_all) ? b.cc_all : (b.cc_all ? [b.cc_all] : [])), when.toISOString(), now, (req.user && req.user.name) || null);
    res.json({ id: info.lastInsertRowid, send_at: when.toISOString(), status: 'pending' });
  });
  app.get('/api/entities/:eid/capital-calls-scheduled-sends', auth, entAccess, roles, (req, res) => {
    const rows = db.prepare('SELECT * FROM capcall_scheduled_sends WHERE entity_id=? ORDER BY send_at DESC').all(parseInt(req.params.eid));
    res.json({ scheduled: rows });
  });
  app.delete('/api/entities/:eid/capital-calls-scheduled-sends/:sid', auth, entAccess, roles, (req, res) => {
    const r = db.prepare("UPDATE capcall_scheduled_sends SET status='canceled' WHERE id=? AND entity_id=? AND status='pending'").run(parseInt(req.params.sid), parseInt(req.params.eid));
    res.json({ success: true, canceled: r.changes });
  });
  if (!global.__capcallScheduler) {
    global.__capcallScheduler = setInterval(async () => {
      try {
        const due = db.prepare("SELECT * FROM capcall_scheduled_sends WHERE status='pending' AND send_at <= ? ORDER BY send_at").all(new Date().toISOString());
        for (const row of due) {
          const claimed = db.prepare("UPDATE capcall_scheduled_sends SET status='sending' WHERE id=? AND status='pending'").run(row.id);
          if (!claimed.changes) continue;
          let classIds = null, ccAll = [];
          try { classIds = JSON.parse(row.class_ids || 'null'); } catch (e) {}
          try { ccAll = JSON.parse(row.cc_all || '[]'); } catch (e) {}
          let out;
          try { out = await performRealSend(row.entity_id, row.call_id, { class_ids: classIds, cc_all: ccAll }); }
          catch (e) { out = { error: e.message || 'send threw' }; }
          db.prepare("UPDATE capcall_scheduled_sends SET status=?, result=?, ran_at=? WHERE id=?")
            .run(out && out.error ? 'error' : 'done', JSON.stringify(out || {}).slice(0, 4000), new Date().toISOString(), row.id);
        }
      } catch (e) {}
    }, 60000);
    if (global.__capcallScheduler.unref) global.__capcallScheduler.unref();
  }
}

module.exports = { registerCapitalCallRoutes, computeCalc, allocate, buildNoticePdf, buildCalcWorkbook, defaultNoticeConfig };
