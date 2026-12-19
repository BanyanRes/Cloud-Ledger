// ═══════════════════════════════════════════════════════════════════════════
// Distributions — Broz funds workpaper (BROZ Dallas Fund, BROZ Fund I + NCG Fund)
//
// Enter a total distribution amount for the fund. CloudLedger allocates it across
// the fund's members pro-rata by OWNERSHIP %, sourced from the general ledger:
// each member's contributed-capital account (34xxx) balance divided by the total.
//   • BROZ Dallas Fund (entity 10): single fund. Ownership = contributed capital
//     NET of each member's distributions (36xxx), matched by member name.
//   • BROZ Fund I (entity 2) + Banyan Residential NCG Fund I (entity 14): the two
//     funds share members, so one combined module (on Broz Fund I) covers both.
//     The total splits between the funds by their relative Investment-in-Entrada
//     (19001/19002/19003), then within each fund by member ownership %. A member
//     in both funds receives the sum of the two sides.
//
// Builds an auditable Excel calc, an individual distribution notice PDF per member
// on Banyan letterhead (bundled as a ZIP), and can auto-email each member their
// notice from jyun@banyanres.com (Banyan Microsoft 365 tenant, app-only Graph).
//
// Informational only; nothing posts to the GL. Routes are Accountant-accessible.
// ═══════════════════════════════════════════════════════════════════════════
const path = require('path');
const fs = require('fs');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');
const { PDFDocument, StandardFonts, rgb } = require('pdf-lib');

const DEFAULT_LOGO = path.join(__dirname, 'assets', 'banyan-letterhead-logo.jpg');
const DEFAULT_FROM_MAILBOX = 'jyun@banyanres.com';

// ── Fund configuration ───────────────────────────────────────────────────────
// Which entities make up each distribution "fund", and how members + ownership
// are derived from the GL. Members come from the contributed-capital accounts
// (code 34xxx, name "Contributed Capital - <member>"); the member name is the
// account name after that prefix. net_distributions nets the matching 36xxx
// "Distribution - <member>" account into the weight. net_into folds one member's
// balance into another (e.g. the "Ben" contra into BROZ Management). split
// divides one account's balance across several members by fixed fractions
// (e.g. the single "Mike & Meghan Robinson" account 50/50 into Michael/Meghann).
const CONTRIB_RE = /^34/;
const DISTRIB_RE = /^36/;
const DIST_FUNDS = {
  10: {
    label: 'BROZ Dallas Fund',
    mode: 'single',
    subfunds: [{ entity_id: 10, label: 'BROZ Dallas Fund', net_distributions: true }],
  },
  2: {
    label: 'BROZ Fund I + NCG Fund',
    mode: 'combined',
    split_accounts: ['19001', '19002', '19003'], // Investment in Bridge Banyan QOZB I/II/III
    subfunds: [
      {
        entity_id: 2, label: 'Broz Fund', net_distributions: false,
        net_into: [['Ben', 'BROZ Management']],
        split: [['Mike & Meghan Robinson', [['Michael Robinson', 0.5], ['Meghann Robinson', 0.5]]]],
      },
      { entity_id: 14, label: 'NCG Fund', net_distributions: false },
    ],
  },
};
// Entity ids that get a Distributions page (the combined fund lives on Broz Fund I;
// NCG, entity 14, is folded into it and has no page of its own).
function isDistributionEntity(eid) { return !!DIST_FUNDS[Number(eid)]; }

// ── helpers ──────────────────────────────────────────────────────────────────
const round2 = (n) => Math.round((Number(n) || 0) * 100) / 100;
const round4 = (n) => Math.round((Number(n) || 0) * 10000) / 10000;
function safeName(s) { return String(s || '').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim(); }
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
const fmtPct = (f) => ((Number(f) || 0) * 100).toFixed(4) + '%';
const stripPrefix = (name, label) => String(name || '').replace(new RegExp('^\\s*' + label + '\\s*[-\u2013\u2014]\\s*', 'i'), '').trim();

// Member ownership weights for one sub-fund, from the GL as of `asOf` (or current
// when omitted). Returns [{ member, weight }], positive weights only.
function membersForSubfund(computeBalances, sf, asOf) {
  const rows = computeBalances(sf.entity_id, asOf ? { as_of: asOf } : {}) || [];
  const weights = new Map();
  const add = (name, w) => weights.set(name, round2((weights.get(name) || 0) + w));
  for (const r of rows) {
    if (!CONTRIB_RE.test(String(r.code))) continue;
    add(stripPrefix(r.name, 'Contributed Capital'), Number(r.balance) || 0);
  }
  if (sf.net_distributions) {
    for (const r of rows) {
      if (!DISTRIB_RE.test(String(r.code))) continue;
      const nm = stripPrefix(r.name, 'Distribution');
      if (weights.has(nm)) add(nm, Number(r.balance) || 0); // 36xxx balance is negative
    }
  }
  for (const [from, to] of (sf.net_into || [])) {
    if (weights.has(from)) { add(to, weights.get(from)); weights.delete(from); }
  }
  for (const [acct, parts] of (sf.split || [])) {
    if (!weights.has(acct)) continue;
    const w = weights.get(acct); weights.delete(acct);
    for (const [nm, frac] of parts) add(nm, round2(w * frac));
  }
  return [...weights.entries()]
    .map(([member, weight]) => ({ member, weight: round2(weight) }))
    .filter((m) => m.weight > 0.005)
    .sort((a, b) => a.member.localeCompare(b.member));
}

// Sum of the Investment-in-Entrada accounts for a sub-fund (the fund-level split basis).
function investmentFor(computeBalances, eid, accounts, asOf) {
  const rows = computeBalances(eid, asOf ? { as_of: asOf } : {}) || [];
  const set = new Set(accounts.map(String));
  return round2(rows.filter((r) => set.has(String(r.code))).reduce((s, r) => s + (Number(r.balance) || 0), 0));
}

// Penny-accurate pro-rata allocation of `total` across `weights` (largest-remainder
// method), so the per-member amounts sum EXACTLY to `total`.
function allocate(weights, total) {
  const cents = Math.round((Number(total) || 0) * 100);
  const totalW = weights.reduce((a, b) => a + Math.max(b, 0), 0);
  if (totalW <= 0 || cents === 0) return weights.map(() => 0);
  const raw = weights.map((w) => (Math.max(w, 0) / totalW) * cents);
  const floorC = raw.map((r) => Math.floor(r));
  let remainder = cents - floorC.reduce((a, b) => a + b, 0);
  const order = raw.map((r, i) => ({ i, frac: r - Math.floor(r), w: weights[i] }))
    .sort((a, b) => (b.frac - a.frac) || (b.w - a.w));
  for (let k = 0; k < remainder && order.length; k++) floorC[order[k % order.length].i] += 1;
  return floorC.map((c) => c / 100);
}

// Build the computed distribution calc for a given total, as of `asOf`.
// Returns { mode, fund_label, subfunds, split, lines, totals }.
//   lines: [{ member, this_dist, detail: [{ label, entity_id, weight, pct, amount }] }]
function computeDistribution(computeBalances, eid, total, asOf) {
  const cfg = DIST_FUNDS[Number(eid)];
  if (!cfg) throw new Error('Distributions are not configured for this entity.');
  const T = round2(total);

  // Per sub-fund: members, total weight, investment, split ratio and $ portion.
  const subs = cfg.subfunds.map((sf) => {
    const members = membersForSubfund(computeBalances, sf, asOf);
    const totalW = round2(members.reduce((s, m) => s + m.weight, 0));
    const investment = cfg.mode === 'combined'
      ? investmentFor(computeBalances, sf.entity_id, cfg.split_accounts, asOf) : totalW;
    return { sf, members, totalW, investment };
  });

  // Fund-level split (combined only): ratio by relative investment, rounded to
  // 4 dp with the last sub-fund plugged so the ratios and the $ portions both
  // foot exactly to the entered total.
  const totalInv = round2(subs.reduce((s, x) => s + x.investment, 0));
  let ratios = subs.map((x) => (totalInv > 0 ? round4(x.investment / totalInv) : 0));
  if (subs.length > 1) ratios[ratios.length - 1] = round4(1 - ratios.slice(0, -1).reduce((a, b) => a + b, 0));
  else ratios = [1];
  const portions = ratios.map((r) => round2(T * r));
  if (subs.length > 1) portions[portions.length - 1] = round2(T - portions.slice(0, -1).reduce((a, b) => a + b, 0));

  // Allocate each sub-fund's portion across its members, then combine by member.
  const byMember = new Map(); // member -> { member, this_dist, detail: [] }
  subs.forEach((x, si) => {
    x.portion = portions[si]; x.ratio = ratios[si];
    const alloc = allocate(x.members.map((m) => m.weight), x.portion);
    x.members.forEach((m, mi) => {
      const amount = alloc[mi];
      const pct = x.totalW ? m.weight / x.totalW : 0;
      const row = byMember.get(m.member) || { member: m.member, this_dist: 0, detail: [] };
      row.detail.push({ label: x.sf.label, entity_id: x.sf.entity_id, weight: m.weight, pct, amount });
      row.this_dist = round2(row.this_dist + amount);
      byMember.set(m.member, row);
    });
  });

  const lines = [...byMember.values()].sort((a, b) => a.member.localeCompare(b.member));
  const totals = {
    this_dist: round2(lines.reduce((s, l) => s + l.this_dist, 0)),
    by_subfund: subs.map((x) => ({ label: x.sf.label, entity_id: x.sf.entity_id, investment: x.investment, ratio: x.ratio, portion: x.portion, total_weight: x.totalW })),
  };
  return {
    mode: cfg.mode, fund_label: cfg.label,
    split: cfg.mode === 'combined' ? { total_investment: totalInv, subfunds: totals.by_subfund } : null,
    subfunds: totals.by_subfund, lines, totals,
  };
}

// ── Notice wording ───────────────────────────────────────────────────────────
function defaultNoticeConfig(fundName) {
  return {
    delivery: 'VIA ELECTRONIC DELIVERY',
    heading: '{fund} — Distribution dated {dist_date}',
    greeting: 'Dear {member},',
    intro: 'We are pleased to advise that {fund} is making a distribution to its members as of {dist_date}. Your share of this distribution, determined by your pro-rata ownership interest in the fund, is set out below.',
    amount_line: 'Your distribution for this period is {amount}.',
    remit_intro: 'This distribution will be remitted to the account you have on file with us. No action is required on your part.',
    contact: 'If you have any questions about this distribution, please do not hesitate to contact our CAO, Jimmy Yun, at jyun@banyanres.com.',
    signoff: 'Regards,',
    signer: 'Jimmy Yun',
    signer_title: 'Chief Accounting Officer, Banyan Residential, LLC',
  };
}
function mergeNoticeConfig(fundName, stored) {
  const d = defaultNoticeConfig(fundName);
  if (!stored || typeof stored !== 'object') return d;
  return { ...d, ...stored };
}
function subst(tmpl, vars) {
  return String(tmpl == null ? '' : tmpl).replace(/\{(fund|dist_date|amount|member)\}/g, (_, k) => (vars[k] != null ? vars[k] : ''));
}
function isPng(buf) { return buf && buf.length > 8 && buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4e && buf[3] === 0x47; }

// ── PDF notice builder (pdf-lib) ─────────────────────────────────────────────
async function buildNoticePdf(logoBuf, cfg, vars) {
  const pdf = await PDFDocument.create();
  const W = 612, H = 792, L = 72, R = W - 72, CW = R - L;
  const page = pdf.addPage([W, H]);
  const helv = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);
  const black = rgb(0, 0, 0);
  const size = 11, lh = 15.5;
  let img = null;
  try { img = isPng(logoBuf) ? await pdf.embedPng(logoBuf) : await pdf.embedJpg(logoBuf); } catch { img = null; }
  let y = H - 50;
  if (img) { const lw = 150, lhp = lw * (img.height / img.width); page.drawImage(img, { x: L, y: y - lhp, width: lw, height: lhp }); y = y - lhp - 26; }
  else { y = H - 90; }

  const wrap = (font, fsize, text, maxW) => {
    const words = String(text == null ? '' : text).split(/\s+/).filter(Boolean);
    const out = []; let cur = '';
    for (const w of words) { const t = cur ? cur + ' ' + w : w; if (font.widthOfTextAtSize(t, fsize) > maxW && cur) { out.push(cur); cur = w; } else cur = t; }
    if (cur) out.push(cur); return out.length ? out : [''];
  };
  const para = (text, font = helv, fsize = size) => { for (const ln of wrap(font, fsize, text, CW)) { page.drawText(ln, { x: L, y, size: fsize, font, color: black }); y -= lh; } };
  const blank = (h = lh) => { y -= h; };
  const amountLine = (text) => {
    const parts = String(text).split(/(\{amount\})/);
    const tokens = [];
    for (const p of parts) {
      if (p === '{amount}') tokens.push({ t: vars.amount, f: bold });
      else for (const w of p.split(/(\s+)/)) if (w) tokens.push(/^\s+$/.test(w) ? { t: ' ', f: helv, space: true } : { t: w, f: helv });
    }
    let line = []; const widthOf = (ts) => ts.reduce((s, tk) => s + tk.f.widthOfTextAtSize(tk.t, size), 0);
    const flush = () => { let x = L; for (const tk of line) { page.drawText(tk.t, { x, y, size, font: tk.f, color: black }); x += tk.f.widthOfTextAtSize(tk.t, size); } y -= lh; line = []; };
    for (const tk of tokens) { if (widthOf(line.concat([tk])) > CW && line.length) { flush(); if (!tk.space) line.push(tk); } else line.push(tk); }
    if (line.length) flush();
  };

  para(formatLongDate(vars.dist_date)); blank();
  page.drawText(vars.member || '', { x: L, y, size, font: helv, color: black }); y -= lh;
  if (cfg.delivery) { page.drawText(cfg.delivery, { x: L, y, size, font: helv, color: black }); y -= lh; }
  blank();
  para(subst(cfg.heading, vars), bold); blank();
  if (cfg.greeting) { para(subst(cfg.greeting, Object.assign({}, vars, { member: vars.greeting_name || vars.member }))); blank(); }
  subst(cfg.intro, vars).split(/\n[ \t]*\n/).forEach((p, i, a) => { if (p.trim()) para(p.trim()); if (i < a.length - 1) blank(); });
  blank();
  amountLine(cfg.amount_line || ''); blank();
  if (cfg.remit_intro) { para(subst(cfg.remit_intro, vars)); blank(); }
  subst(cfg.contact, vars).split(/\n[ \t]*\n/).forEach((p, i, a) => { if (p.trim()) para(p.trim()); if (i < a.length - 1) blank(); });
  blank();
  page.drawText(cfg.signoff || 'Regards,', { x: L, y, size, font: helv, color: black }); y -= lh;
  if (cfg.signer) { blank(4); page.drawText(cfg.signer, { x: L, y, size, font: bold, color: black }); y -= lh; }
  if (cfg.signer_title) { page.drawText(cfg.signer_title, { x: L, y, size: 9.5, font: helv, color: black }); y -= lh; }
  return Buffer.from(await pdf.save());
}

// ── Excel calc builder (ExcelJS) ─────────────────────────────────────────────
// Auditable: derived columns and totals are live formulas; the per-member
// allocation ties to the entered total by construction. Columns are sized wide.
async function buildCalcWorkbook(fundLabel, dist, calc) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'CloudLedger';
  const NAVY = 'FF2B3A55', GOLD = 'FFC9A227', LIGHT = 'FFF2F4F7';
  const money = '#,##0.00;(#,##0.00)';
  const pct = '0.0000%';
  const combined = calc.mode === 'combined';
  const ws = wb.addWorksheet('Distribution');

  // Title + inputs
  const lastCol = combined ? 'G' : 'D';
  ws.mergeCells('A1:' + lastCol + '1');
  const t1 = ws.getCell('A1'); t1.value = fundLabel + ' — Distribution'; t1.font = { bold: true, size: 15, color: { argb: NAVY } }; ws.getRow(1).height = 22;
  ws.mergeCells('A2:' + lastCol + '2');
  const parts = [];
  if (dist.dist_number) parts.push('Distribution #' + dist.dist_number);
  if (dist.dist_date) parts.push('Dated ' + formatLongDate(dist.dist_date));
  parts.push('Basis: pro-rata by ownership %' + (combined ? ' (split between funds by Investment in Entrada)' : ' (contributed capital net of distributions)'));
  ws.getCell('A2').value = parts.join('   \u2022   '); ws.getCell('A2').font = { size: 10, color: { argb: 'FF64748B' } };

  ws.getCell('A4').value = 'Total Distribution'; ws.getCell('A4').font = { bold: true };
  const totCell = ws.getCell('B4'); totCell.value = round2(dist.total_amount); totCell.numFmt = money; totCell.font = { bold: true, size: 12, color: { argb: NAVY } };

  let HR = 6;
  if (combined) {
    // Fund-level split summary.
    ws.getCell('A' + HR).value = 'Fund split (by Investment in Entrada)'; ws.getCell('A' + HR).font = { bold: true };
    HR++;
    ['Fund', 'Investment in Entrada', 'Share %', 'Distribution'].forEach((h, i) => {
      const c = ws.getRow(HR).getCell(i + 1); c.value = h; c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } }; c.alignment = { horizontal: i === 0 ? 'left' : 'right' };
    });
    HR++;
    (calc.split.subfunds || []).forEach((s) => {
      const r = ws.getRow(HR); r.getCell(1).value = s.label; r.getCell(2).value = s.investment; r.getCell(2).numFmt = money;
      r.getCell(3).value = s.ratio; r.getCell(3).numFmt = pct; r.getCell(4).value = s.portion; r.getCell(4).numFmt = money; HR++;
    });
    const tr = ws.getRow(HR);
    tr.getCell(1).value = 'Total'; tr.getCell(1).font = { bold: true };
    tr.getCell(2).value = round2(calc.split.total_investment); tr.getCell(2).numFmt = money; tr.getCell(2).font = { bold: true };
    tr.getCell(4).value = round2(dist.total_amount); tr.getCell(4).numFmt = money; tr.getCell(4).font = { bold: true };
    HR += 2;
  }

  // Member detail header
  const headers = combined
    ? ['Member', 'Broz Fund %', 'Broz Fund $', 'NCG Fund %', 'NCG Fund $', 'Total Distribution']
    : ['Member', 'Equity Balance', 'Ownership %', 'Distribution'];
  const hrow = ws.getRow(HR);
  headers.forEach((h, i) => {
    const c = hrow.getCell(i + 1); c.value = h; c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
    c.alignment = { vertical: 'middle', horizontal: i === 0 ? 'left' : 'right', wrapText: true };
    c.border = { bottom: { style: 'thin', color: { argb: GOLD } } };
  });
  hrow.height = 26;

  const detailBy = (line, label) => (line.detail || []).find((d) => d.label === label) || { weight: 0, pct: 0, amount: 0 };
  const first = HR + 1;
  calc.lines.forEach((l, idx) => {
    const r = ws.getRow(first + idx);
    r.getCell(1).value = l.member;
    if (combined) {
      const b = detailBy(l, 'Broz Fund'), n = detailBy(l, 'NCG Fund');
      r.getCell(2).value = b.pct; r.getCell(2).numFmt = pct;
      r.getCell(3).value = b.amount; r.getCell(3).numFmt = money;
      r.getCell(4).value = n.pct; r.getCell(4).numFmt = pct;
      r.getCell(5).value = n.amount; r.getCell(5).numFmt = money;
      r.getCell(6).value = { formula: `C${first + idx}+E${first + idx}` }; r.getCell(6).numFmt = money;
    } else {
      const d = (l.detail && l.detail[0]) || { weight: 0, pct: 0, amount: 0 };
      r.getCell(2).value = d.weight; r.getCell(2).numFmt = money;
      r.getCell(3).value = d.pct; r.getCell(3).numFmt = pct;
      r.getCell(4).value = d.amount; r.getCell(4).numFmt = money;
    }
    if (idx % 2 === 1) for (let c = 1; c <= headers.length; c++) r.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: LIGHT } };
  });
  const last = first + calc.lines.length - 1;
  const TR = last + 1;
  const tr = ws.getRow(TR);
  tr.getCell(1).value = 'Total'; tr.getCell(1).font = { bold: true };
  const sumCol = (col) => ({ formula: `SUM(${col}${first}:${col}${last})` });
  if (combined) {
    tr.getCell(3).value = sumCol('C'); tr.getCell(5).value = sumCol('E'); tr.getCell(6).value = sumCol('F');
    [3, 5, 6].forEach((c) => { tr.getCell(c).numFmt = money; tr.getCell(c).font = { bold: true }; });
  } else {
    tr.getCell(2).value = sumCol('B'); tr.getCell(4).value = sumCol('D');
    [2, 4].forEach((c) => { tr.getCell(c).numFmt = money; tr.getCell(c).font = { bold: true }; });
  }
  for (let c = 1; c <= headers.length; c++) tr.getCell(c).border = { top: { style: 'thin', color: { argb: NAVY } }, bottom: { style: 'double', color: { argb: NAVY } } };

  // Tie-out: entered total vs. allocated total.
  const CK = TR + 2;
  ws.getCell('A' + CK).value = 'Tie-out: entered total \u2212 allocated'; ws.getCell('A' + CK).font = { italic: true, color: { argb: 'FF64748B' } };
  const totalDistCol = combined ? 'F' : 'D';
  const ck = ws.getCell('B' + CK); ck.value = { formula: `B4-${totalDistCol}${TR}` }; ck.numFmt = money; ck.font = { italic: true, color: { argb: 'FF64748B' } };

  ws.columns = combined
    ? [{ width: 40 }, { width: 14 }, { width: 18 }, { width: 14 }, { width: 18 }, { width: 20 }]
    : [{ width: 40 }, { width: 20 }, { width: 16 }, { width: 20 }];
  for (let r = first; r <= TR; r++) for (let c = 2; c <= headers.length; c++) ws.getRow(r).getCell(c).alignment = { horizontal: 'right' };

  // ── Journal Entries tab ─────────────────────────────────────────────────────
  // Suggested booking entries, derived from the Distribution tab by live formula
  // (no hard-coded amounts): each member debit references that member's row, and
  // the control amounts reference the Distribution total row. Assumption: the cash
  // is a return of the fund's Investment in Entrada. For a combined Broz I + NCG
  // distribution, Broz Fund receives the cash and remits NCG's share via an
  // intercompany Due to / Due from (matching the manual workpaper). Informational
  // only — review before posting.
  const INVEST_ACCT = 'Investment in Entrada';
  const je = wb.addWorksheet('Journal Entries', { views: [{ showGridLines: false }] });
  je.columns = [{ width: 6 }, { width: 52 }, { width: 18 }, { width: 18 }];
  je.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.5, right: 0.5, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 } };
  let jr = 1;
  je.mergeCells('A1:D1');
  const jt = je.getCell('A1'); jt.value = fundLabel + ' \u2014 Distribution Journal Entries';
  jt.font = { bold: true, size: 15, color: { argb: NAVY } }; jt.alignment = { horizontal: 'center' }; je.getRow(1).height = 22;
  je.mergeCells('A2:D2');
  je.getCell('A2').value = (dist.dist_date ? 'Dated ' + formatLongDate(dist.dist_date) + '   \u2022   ' : '') + 'Amounts link by formula to the Distribution tab';
  je.getCell('A2').font = { size: 10, color: { argb: 'FF64748B' } }; je.getCell('A2').alignment = { horizontal: 'center' };
  jr = 4;
  const jeSection = (title) => {
    je.mergeCells('A' + jr + ':D' + jr);
    const c = je.getCell('A' + jr); c.value = title; c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } }; c.alignment = { indent: 1 }; je.getRow(jr).height = 18; jr++;
    const hr = je.getRow(jr);
    ['Ref', 'Account / Description', 'Debit', 'Credit'].forEach((h, i) => {
      const cc = hr.getCell(i + 1); cc.value = h; cc.font = { bold: true, color: { argb: NAVY } };
      cc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF1F6' } };
      cc.alignment = { horizontal: i === 0 ? 'center' : (i >= 2 ? 'right' : 'left') };
      cc.border = { bottom: { style: 'thin', color: { argb: GOLD } } };
    });
    jr++;
  };
  const jeLine = (ref, name, debit, credit, indent, bold) => {
    const r = je.getRow(jr);
    if (ref) { r.getCell(1).value = ref; r.getCell(1).font = { bold: true }; r.getCell(1).alignment = { horizontal: 'center' }; }
    const nc = r.getCell(2); nc.value = name; nc.alignment = { horizontal: 'left', indent: indent == null ? 1 : indent };
    if (bold) nc.font = { bold: true };
    if (debit !== undefined) { const c = r.getCell(3); c.value = debit; c.numFmt = money; if (bold) c.font = { bold: true }; }
    if (credit !== undefined) { const c = r.getCell(4); c.value = credit; c.numFmt = money; if (bold) c.font = { bold: true }; }
    jr++;
    return r.number;
  };
  const jeTotal = (fromRow, toRow) => {
    const r = je.getRow(jr);
    r.getCell(3).value = { formula: `SUM(C${fromRow}:C${toRow})` };
    r.getCell(4).value = { formula: `SUM(D${fromRow}:D${toRow})` };
    [3, 4].forEach((c) => { r.getCell(c).numFmt = money; r.getCell(c).font = { bold: true }; r.getCell(c).border = { top: { style: 'thin', color: { argb: NAVY } }, bottom: { style: 'double', color: { argb: NAVY } } }; });
    jr++;
  };
  const jeNarr = (text) => {
    je.mergeCells('A' + jr + ':D' + jr);
    const c = je.getCell('A' + jr); c.value = text; c.font = { italic: true, size: 9, color: { argb: 'FF64748B' } }; c.alignment = { horizontal: 'left', indent: 1 }; jr++;
  };

  if (combined) {
    const brozTot = `Distribution!C${TR}`, ncgTot = `Distribution!E${TR}`, grand = `Distribution!F${TR}`;
    const brozMembers = [], ncgMembers = [];
    calc.lines.forEach((l, idx) => {
      const b = detailBy(l, 'Broz Fund'), n = detailBy(l, 'NCG Fund');
      if (b.amount > 0.005) brozMembers.push({ member: l.member, row: first + idx });
      if (n.amount > 0.005) ncgMembers.push({ member: l.member, row: first + idx });
    });
    const sub = (calc.split && calc.split.subfunds) || [];
    const subBroz = (sub[0] && sub[0].label) || 'Broz Fund';
    const subNcg = (sub[1] && sub[1].label) || 'NCG Fund';
    // Broz Fund (receives the cash; remits NCG's share)
    jeSection(subBroz);
    let s = jr;
    jeLine('1)', 'Cash', { formula: grand }, undefined, 1);
    jeLine('', INVEST_ACCT, undefined, { formula: brozTot }, 3);
    jeLine('', 'Due to ' + subNcg, undefined, { formula: ncgTot }, 3);
    jeTotal(s, jr - 1); jeNarr('To record cash received from the ' + INVEST_ACCT + ' distribution and the amount due to ' + subNcg + '.'); jr++;
    s = jr;
    brozMembers.forEach((m, i) => jeLine(i === 0 ? '2)' : '', m.member, { formula: `Distribution!C${m.row}` }, undefined, 1));
    jeLine('', 'Cash', undefined, { formula: `SUM(C${s}:C${jr - 1})` }, 3);
    jeTotal(s, jr - 1); jeNarr('To record distributions to ' + subBroz + ' members.'); jr++;
    s = jr;
    jeLine('3)', 'Due to ' + subNcg, { formula: ncgTot }, undefined, 1);
    jeLine('', 'Cash', undefined, { formula: ncgTot }, 3);
    jeTotal(s, jr - 1); jeNarr('To remit ' + subNcg + '\u2019s share of the distribution.'); jr += 2;
    // NCG Fund (settles via the intercompany)
    jeSection(subNcg);
    s = jr;
    jeLine('1)', 'Due from ' + subBroz, { formula: ncgTot }, undefined, 1);
    jeLine('', INVEST_ACCT, undefined, { formula: ncgTot }, 3);
    jeTotal(s, jr - 1); jeNarr('To record ' + subNcg + ' share of the ' + INVEST_ACCT + ' distribution.'); jr++;
    s = jr;
    ncgMembers.forEach((m, i) => jeLine(i === 0 ? '2)' : '', m.member, { formula: `Distribution!E${m.row}` }, undefined, 1));
    jeLine('', 'Due from ' + subBroz, undefined, { formula: `SUM(C${s}:C${jr - 1})` }, 3);
    jeTotal(s, jr - 1); jeNarr('To record distributions to ' + subNcg + ' members.');
  } else {
    jeSection(fundLabel);
    const s = jr;
    calc.lines.forEach((l, idx) => jeLine(idx === 0 ? '1)' : '', l.member, { formula: `Distribution!D${first + idx}` }, undefined, 1));
    jeLine('', 'Cash', undefined, { formula: `SUM(C${s}:C${jr - 1})` }, 3);
    jeTotal(s, jr - 1); jeNarr('To record distributions to members.');
  }

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// ── Microsoft Graph mailer (tenant-aware) ────────────────────────────────────
// Distribution notices send from jyun@banyanres.com, which lives in the Banyan
// Microsoft 365 tenant, so a banyanres.com sender authenticates with the Banyan
// app registration (MS_* env). A clrail.com sender would use the County Line Rail
// app (CLR_MS_*). Both are app-only (client-credentials), each scoped by an Entra
// Application Access Policy to its allowed mailbox(es).
const CLR_DEFAULT_TENANT = 'b4a1c01e-9c28-48d5-9fb2-2e1145985d8f';
const CLR_DEFAULT_CLIENT = '3af4f20b-6e1c-497b-a56d-83c230a08479';
function graphCredsForMailbox(mailbox) {
  const m = String(mailbox || '').toLowerCase();
  if (m.endsWith('@clrail.com')) {
    return { tenant: process.env.CLR_MS_TENANT_ID || CLR_DEFAULT_TENANT, client: process.env.CLR_MS_CLIENT_ID || CLR_DEFAULT_CLIENT, secret: process.env.CLR_MS_CLIENT_SECRET, label: 'County Line Rail', secretVar: 'CLR_MS_CLIENT_SECRET' };
  }
  return { tenant: process.env.MS_TENANT_ID, client: process.env.MS_CLIENT_ID, secret: process.env.MS_CLIENT_SECRET, label: 'Banyan', secretVar: 'MS_CLIENT_SECRET' };
}
function graphConfiguredForMailbox(mailbox) { const c = graphCredsForMailbox(mailbox); return !!(c.tenant && c.client && c.secret); }
async function graphToken(creds) {
  if (!(creds && creds.tenant && creds.client && creds.secret)) return null;
  const url = 'https://login.microsoftonline.com/' + encodeURIComponent(creds.tenant) + '/oauth2/v2.0/token';
  const body = new URLSearchParams({ client_id: creds.client, client_secret: creds.secret, scope: 'https://graph.microsoft.com/.default', grant_type: 'client_credentials' });
  const r = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body });
  if (!r.ok) throw new Error('Graph token ' + r.status + ': ' + (await r.text()).slice(0, 200));
  return (await r.json()).access_token;
}
async function graphSendMail(mailbox, { to, cc, subject, html, attachments }) {
  const creds = graphCredsForMailbox(mailbox);
  if (!creds.secret) return { ok: false, reason: creds.label + ' email is not configured yet \u2014 set ' + creds.secretVar + ' (and the matching tenant/client IDs) in the CloudLedger environment.' };
  let token;
  try { token = await graphToken(creds); } catch (e) { return { ok: false, reason: e.message }; }
  if (!token) return { ok: false, reason: creds.label + ' email is not configured.' };
  const addrs = (v) => (Array.isArray(v) ? v : String(v == null ? '' : v).split(/[\s,;]+/)).map((a) => String(a).trim()).filter(Boolean).map((a) => ({ emailAddress: { address: a } }));
  const message = { subject: subject || '', body: { contentType: 'HTML', content: html || '' }, toRecipients: addrs(to), ccRecipients: addrs(cc) };
  if (attachments && attachments.length) message.attachments = attachments.map((a) => ({ '@odata.type': '#microsoft.graph.fileAttachment', name: a.filename, contentType: a.contentType || 'application/pdf', contentBytes: Buffer.from(a.buffer).toString('base64') }));
  const url = 'https://graph.microsoft.com/v1.0/users/' + encodeURIComponent(mailbox) + '/sendMail';
  try {
    const r = await fetch(url, { method: 'POST', headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' }, body: JSON.stringify({ message, saveToSentItems: true }) });
    if (r.status === 202) return { ok: true };
    return { ok: false, reason: 'Graph sendMail ' + r.status + ': ' + (await r.text()).slice(0, 300) };
  } catch (e) { return { ok: false, reason: e.message }; }
}
function noticeEmailHtml(cfg, vars) {
  cfg = cfg || {};
  const esc = (s) => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const introParas = subst(cfg.intro || '', vars).split(/\n[ \t]*\n/).filter((p) => p.trim()).map((p) => '<p>' + esc(p.trim()) + '</p>').join('');
  const amt = esc(vars.amount || '');
  const amountLine = esc(subst(cfg.amount_line || '', vars)).replace(amt, '<strong>' + amt + '</strong>');
  return '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#111;line-height:1.5;max-width:640px;">'
    + (cfg.greeting ? '<p>' + esc(subst(cfg.greeting, Object.assign({}, vars, { member: vars.greeting_name || vars.member }))) + '</p>' : '')
    + introParas
    + '<p>' + amountLine + '</p>'
    + (cfg.remit_intro ? '<p>' + esc(subst(cfg.remit_intro, vars)) + '</p>' : '')
    + subst(cfg.contact || '', vars).split(/\n[ \t]*\n/).filter((p) => p.trim()).map((p) => '<p>' + esc(p.trim()) + '</p>').join('')
    + '<p style="margin-top:16px;margin-bottom:2px;">' + esc(cfg.signoff || 'Regards,') + '</p>'
    + (cfg.signer ? '<p style="margin:0;"><strong>' + esc(cfg.signer) + '</strong></p>' : '')
    + (cfg.signer_title ? '<p style="margin:0;font-size:12px;color:#444;">' + esc(cfg.signer_title) + '</p>' : '')
    + '</div>';
}

// ── schema ───────────────────────────────────────────────────────────────────
function ensureSchema(db) {
  db.exec(`
    CREATE TABLE IF NOT EXISTS distributions (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      entity_id INTEGER NOT NULL REFERENCES entities(id) ON DELETE CASCADE,
      dist_number INTEGER,
      dist_date TEXT,
      total_amount REAL NOT NULL DEFAULT 0,
      as_of TEXT,
      purpose TEXT,
      notice_config TEXT NOT NULL DEFAULT '{}',
      status TEXT NOT NULL DEFAULT 'draft',
      created_at TEXT, updated_at TEXT, created_by INTEGER, created_by_name TEXT
    );
    CREATE INDEX IF NOT EXISTS idx_dist_entity ON distributions(entity_id);
    CREATE TABLE IF NOT EXISTS distribution_lines (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      dist_id INTEGER NOT NULL REFERENCES distributions(id) ON DELETE CASCADE,
      member TEXT NOT NULL,
      this_dist REAL NOT NULL DEFAULT 0,
      detail TEXT,
      sort_order INTEGER DEFAULT 0,
      email_status TEXT, email_to TEXT, email_cc TEXT, email_sent_at TEXT, email_error TEXT
    );
    CREATE INDEX IF NOT EXISTS idx_dist_lines_dist ON distribution_lines(dist_id);
    CREATE TABLE IF NOT EXISTS dist_member_contacts (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      entity_id INTEGER NOT NULL,
      member TEXT NOT NULL,
      email TEXT, cc_email TEXT, contact_name TEXT, updated_at TEXT,
      UNIQUE(entity_id, member)
    );
    CREATE TABLE IF NOT EXISTS dist_settings (
      entity_id INTEGER PRIMARY KEY,
      from_mailbox TEXT, from_name TEXT, test_recipients TEXT, updated_at TEXT
    );
    CREATE TABLE IF NOT EXISTS dist_scheduled_sends (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      entity_id INTEGER NOT NULL, dist_id INTEGER NOT NULL,
      members TEXT, cc_all TEXT, send_at TEXT NOT NULL,
      status TEXT NOT NULL DEFAULT 'pending', result TEXT,
      created_at TEXT, created_by_name TEXT, ran_at TEXT
    );
  `);
}

// ── routes ───────────────────────────────────────────────────────────────────
function registerDistributionRoutes(app, ctx) {
  const { db, auth, requireEntityAccess, requireRole, computeBalances } = ctx;
  ensureSchema(db);
  const roles = requireRole('Admin', 'Accountant');
  const entAccess = requireEntityAccess ? requireEntityAccess() : (req, res, next) => next();
  const getEntity = (eid) => db.prepare('SELECT id, name, code FROM entities WHERE id = ?').get(eid);
  const fundLabelFor = (eid) => (DIST_FUNDS[Number(eid)] && DIST_FUNDS[Number(eid)].label) || (getEntity(eid) || {}).name || 'Fund';
  const splitEmails = (s) => String(s || '').split(/[\s,;]+/).map((x) => x.trim()).filter(Boolean);

  function getSettings(eid) {
    const row = db.prepare('SELECT * FROM dist_settings WHERE entity_id = ?').get(eid) || {};
    return { from_mailbox: row.from_mailbox || DEFAULT_FROM_MAILBOX, from_name: row.from_name || '', test_recipients: row.test_recipients || '' };
  }

  function noticeVars(fundLabel, dist, line) {
    const contact = db.prepare('SELECT contact_name FROM dist_member_contacts WHERE entity_id = ? AND member = ?').get(dist.entity_id, line.member);
    return {
      fund: fundLabel, member: line.member,
      greeting_name: (contact && contact.contact_name && contact.contact_name.trim()) ? contact.contact_name.trim() : line.member,
      amount: fmtMoney(line.this_dist), dist_date: dist.dist_date,
    };
  }

  function loadDist(eid, id) {
    const dist = db.prepare('SELECT * FROM distributions WHERE id = ? AND entity_id = ?').get(id, eid);
    if (!dist) return null;
    const rawLines = db.prepare('SELECT * FROM distribution_lines WHERE dist_id = ? ORDER BY sort_order, id').all(id);
    const lines = rawLines.map((l) => { let detail = []; try { detail = JSON.parse(l.detail || '[]'); } catch {} return { id: l.id, member: l.member, this_dist: round2(l.this_dist), detail, email_status: l.email_status || null, email_to: l.email_to || null, email_sent_at: l.email_sent_at || null, email_error: l.email_error || null }; });
    let notice_config; try { notice_config = JSON.parse(dist.notice_config || '{}'); } catch { notice_config = {}; }
    const fundLabel = fundLabelFor(eid);
    const mode = (DIST_FUNDS[Number(eid)] || {}).mode || 'single';
    const totals = { this_dist: round2(lines.reduce((s, l) => s + l.this_dist, 0)) };
    return { dist, lines, totals, mode, notice_config: mergeNoticeConfig(fundLabel, notice_config), fund_label: fundLabel };
  }

  async function performRealSend(eid, id, opts) {
    opts = opts || {};
    const data = loadDist(eid, id);
    if (!data) return { error: 'Distribution not found' };
    if (!data.lines.length) return { error: 'This distribution has no member lines.' };
    const settings = getSettings(eid);
    const fromMailbox = (opts.from_mailbox || settings.from_mailbox || DEFAULT_FROM_MAILBOX).trim();
    if (!graphConfiguredForMailbox(fromMailbox)) { const c = graphCredsForMailbox(fromMailbox); return { error: c.label + ' email is not configured.' }; }
    const logoBuf = fs.readFileSync(DEFAULT_LOGO);
    const subject = data.fund_label + ' \u2014 Distribution Notice' + (data.dist.dist_date ? ' (' + formatLongDate(data.dist.dist_date) + ')' : '');
    const ccAll = (Array.isArray(opts.cc_all) ? opts.cc_all : (opts.cc_all ? [opts.cc_all] : [])).map((x) => String(x).trim()).filter(Boolean);
    const only = Array.isArray(opts.members) && opts.members.length ? new Set(opts.members.map(String)) : null;
    const contacts = {};
    for (const c of db.prepare('SELECT member, email, cc_email FROM dist_member_contacts WHERE entity_id = ?').all(eid)) contacts[c.member] = c;
    const now = new Date().toISOString();
    const updLine = db.prepare('UPDATE distribution_lines SET email_status=?, email_to=?, email_cc=?, email_sent_at=?, email_error=? WHERE id=?');
    const results = [];
    for (const line of data.lines) {
      if (only && !only.has(String(line.member))) continue;
      const c = contacts[line.member] || {};
      if (!c.email) { updLine.run('skipped', null, null, null, 'No email on file', line.id); results.push({ member: line.member, status: 'skipped', error: 'No email on file' }); continue; }
      const vars = noticeVars(data.fund_label, data.dist, line);
      const pdf = await buildNoticePdf(logoBuf, data.notice_config, vars);
      const cc = [c.cc_email, ...ccAll].filter(Boolean).join(', ') || null;
      const out = await graphSendMail(fromMailbox, { to: c.email, cc, subject, html: noticeEmailHtml(data.notice_config, vars), attachments: [{ filename: safeName(data.fund_label + ' - Distribution - ' + line.member) + '.pdf', buffer: pdf }] });
      const status = out.ok ? 'sent' : 'failed';
      updLine.run(status, c.email, cc, out.ok ? now : null, out.ok ? null : out.reason, line.id);
      results.push({ member: line.member, email: c.email, status, error: out.ok ? null : out.reason });
    }
    const sent = results.filter((r) => r.status === 'sent').length;
    if (sent > 0) db.prepare('UPDATE distributions SET status=?, updated_at=? WHERE id=?').run('sent', now, id);
    return { from: fromMailbox, sent, failed: results.filter((r) => r.status === 'failed').length, skipped: results.filter((r) => r.status === 'skipped').length, results };
  }

  // Live preview (no persistence).
  app.post('/api/entities/:eid/distributions/preview', auth, entAccess, roles, (req, res) => {
    try {
      const eid = parseInt(req.params.eid);
      if (!isDistributionEntity(eid)) return res.status(400).json({ error: 'Distributions are not configured for this entity.' });
      const total = Number(req.body.total_amount || 0);
      const calc = computeDistribution(computeBalances, eid, total, req.body.as_of || null);
      res.json({ entity_id: eid, total_amount: round2(total), ...calc });
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  // Export the calc from the preview (no save needed). Literal path before /:id.
  app.get('/api/entities/:eid/distributions/preview.xlsx', auth, entAccess, roles, async (req, res) => {
    try {
      const eid = parseInt(req.params.eid);
      if (!isDistributionEntity(eid)) return res.status(400).json({ error: 'Distributions are not configured for this entity.' });
      const total = Number(req.query.total || 0);
      const calc = computeDistribution(computeBalances, eid, total, req.query.as_of || null);
      if (!calc.lines.length) return res.status(400).json({ error: 'This fund has no members to allocate against.' });
      const dist = { dist_number: null, dist_date: req.query.dist_date || null, total_amount: round2(total) };
      const buf = await buildCalcWorkbook(fundLabelFor(eid), dist, calc);
      const fn = safeName(fundLabelFor(eid) + ' - Distribution' + (req.query.dist_date ? ' ' + req.query.dist_date : '') + ' - Calculation') + '.xlsx';
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader('Content-Disposition', 'attachment; filename="' + fn + '"');
      res.send(buf);
    } catch (e) { res.status(500).json({ error: e.message || 'Excel export failed' }); }
  });

  app.get('/api/entities/:eid/distributions', auth, entAccess, roles, (req, res) => {
    const rows = db.prepare(`SELECT id, dist_number, dist_date, total_amount, status, purpose, created_at, created_by_name FROM distributions WHERE entity_id = ? ORDER BY COALESCE(dist_date,'') DESC, id DESC`).all(req.params.eid);
    res.json({ distributions: rows });
  });

  app.post('/api/entities/:eid/distributions', auth, entAccess, roles, (req, res) => {
    try {
      const eid = parseInt(req.params.eid);
      if (!isDistributionEntity(eid)) return res.status(400).json({ error: 'Distributions are not configured for this entity.' });
      const b = req.body || {};
      const total = Number(b.total_amount || 0);
      if (!(total > 0)) return res.status(400).json({ error: 'Enter a total distribution amount greater than zero.' });
      const calc = computeDistribution(computeBalances, eid, total, b.as_of || null);
      if (!calc.lines.length) return res.status(400).json({ error: 'This fund has no members to allocate against.' });
      const now = new Date().toISOString();
      const maxNo = db.prepare('SELECT MAX(dist_number) AS n FROM distributions WHERE entity_id = ?').get(eid);
      const distNumber = Number.isFinite(b.dist_number) ? b.dist_number : ((maxNo && maxNo.n ? maxNo.n : 0) + 1);
      const noticeCfg = mergeNoticeConfig(fundLabelFor(eid), b.notice_config);
      const info = db.prepare(`INSERT INTO distributions (entity_id, dist_number, dist_date, total_amount, as_of, purpose, notice_config, status, created_at, updated_at, created_by, created_by_name) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)`).run(
        eid, distNumber, b.dist_date || null, round2(total), b.as_of || null, b.purpose || null, JSON.stringify(noticeCfg), b.status || 'draft', now, now, (req.user && req.user.id) || null, (req.user && req.user.name) || null);
      const distId = info.lastInsertRowid;
      const ins = db.prepare('INSERT INTO distribution_lines (dist_id, member, this_dist, detail, sort_order) VALUES (?,?,?,?,?)');
      db.transaction(() => { calc.lines.forEach((l, i) => ins.run(distId, l.member, l.this_dist, JSON.stringify(l.detail || []), i)); })();
      res.json({ id: distId, dist_number: distNumber });
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  app.get('/api/entities/:eid/distributions/:id', auth, entAccess, roles, (req, res) => {
    const data = loadDist(parseInt(req.params.eid), parseInt(req.params.id));
    if (!data) return res.status(404).json({ error: 'Distribution not found' });
    res.json(data);
  });

  app.patch('/api/entities/:eid/distributions/:id', auth, entAccess, roles, (req, res) => {
    try {
      const eid = parseInt(req.params.eid), id = parseInt(req.params.id);
      const dist = db.prepare('SELECT * FROM distributions WHERE id = ? AND entity_id = ?').get(id, eid);
      if (!dist) return res.status(404).json({ error: 'Distribution not found' });
      const b = req.body || {};
      const now = new Date().toISOString();
      const total = b.total_amount !== undefined ? Number(b.total_amount) : dist.total_amount;
      const asOf = b.as_of !== undefined ? (b.as_of || null) : dist.as_of;
      const reallocate = (b.total_amount !== undefined && Number(b.total_amount) !== dist.total_amount) || (b.as_of !== undefined && (b.as_of || null) !== dist.as_of);
      let noticeCfg = dist.notice_config;
      if (b.notice_config !== undefined) noticeCfg = JSON.stringify(mergeNoticeConfig(fundLabelFor(eid), b.notice_config));
      db.prepare(`UPDATE distributions SET dist_number=?, dist_date=?, total_amount=?, as_of=?, purpose=?, notice_config=?, status=?, updated_at=? WHERE id=? AND entity_id=?`).run(
        b.dist_number !== undefined ? b.dist_number : dist.dist_number,
        b.dist_date !== undefined ? (b.dist_date || null) : dist.dist_date,
        round2(total), asOf, b.purpose !== undefined ? (b.purpose || null) : dist.purpose, noticeCfg,
        b.status !== undefined ? b.status : dist.status, now, id, eid);
      if (reallocate) {
        const calc = computeDistribution(computeBalances, eid, total, asOf);
        db.prepare('DELETE FROM distribution_lines WHERE dist_id = ?').run(id);
        const ins = db.prepare('INSERT INTO distribution_lines (dist_id, member, this_dist, detail, sort_order) VALUES (?,?,?,?,?)');
        db.transaction(() => { calc.lines.forEach((l, i) => ins.run(id, l.member, l.this_dist, JSON.stringify(l.detail || []), i)); })();
      }
      res.json({ success: true, reallocated: reallocate });
    } catch (e) { res.status(400).json({ error: e.message }); }
  });

  app.delete('/api/entities/:eid/distributions/:id', auth, entAccess, roles, (req, res) => {
    db.prepare('DELETE FROM distributions WHERE id = ? AND entity_id = ?').run(req.params.id, req.params.eid);
    res.json({ success: true });
  });

  app.get('/api/entities/:eid/distributions/:id/calc.xlsx', auth, entAccess, roles, async (req, res) => {
    try {
      const eid = parseInt(req.params.eid), id = parseInt(req.params.id);
      const data = loadDist(eid, id);
      if (!data) return res.status(404).json({ error: 'Distribution not found' });
      const calc = { mode: data.mode, fund_label: data.fund_label, lines: data.lines, split: null, subfunds: [] };
      // Rebuild split/subfund summary from the stored lines for the workbook header.
      if (data.mode === 'combined') {
        const by = {}; let totalInv = 0;
        data.lines.forEach((l) => (l.detail || []).forEach((d) => { by[d.label] = by[d.label] || { label: d.label, entity_id: d.entity_id, portion: 0, total_weight: 0 }; by[d.label].portion = round2(by[d.label].portion + d.amount); by[d.label].total_weight = round2(by[d.label].total_weight + d.weight); }));
        calc.split = { total_investment: null, subfunds: Object.values(by).map((s) => ({ ...s, investment: null, ratio: data.totals.this_dist ? round4(s.portion / data.totals.this_dist) : 0 })) };
      }
      const buf = await buildCalcWorkbook(data.fund_label, { dist_number: data.dist.dist_number, dist_date: data.dist.dist_date, total_amount: data.dist.total_amount }, calc);
      const fn = safeName(data.fund_label + ' - Distribution' + (data.dist.dist_date ? ' ' + data.dist.dist_date : '') + ' - Calculation') + '.xlsx';
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader('Content-Disposition', 'attachment; filename="' + fn + '"');
      res.send(buf);
    } catch (e) { res.status(500).json({ error: e.message || 'Excel export failed' }); }
  });

  app.get('/api/entities/:eid/distributions/:id/notices/:lineId.pdf', auth, entAccess, roles, async (req, res) => {
    try {
      const data = loadDist(parseInt(req.params.eid), parseInt(req.params.id));
      if (!data) return res.status(404).json({ error: 'Distribution not found' });
      const line = data.lines.find((l) => l.id === parseInt(req.params.lineId));
      if (!line) return res.status(404).json({ error: 'Member not found on this distribution' });
      const pdf = await buildNoticePdf(fs.readFileSync(DEFAULT_LOGO), data.notice_config, noticeVars(data.fund_label, data.dist, line));
      res.setHeader('Content-Type', 'application/pdf');
      res.setHeader('Content-Disposition', 'attachment; filename="' + safeName(data.fund_label + ' - Distribution - ' + line.member) + '.pdf"');
      res.send(pdf);
    } catch (e) { res.status(500).json({ error: e.message || 'Notice generation failed' }); }
  });

  app.get('/api/entities/:eid/distributions/:id/notices.zip', auth, entAccess, roles, async (req, res) => {
    try {
      const data = loadDist(parseInt(req.params.eid), parseInt(req.params.id));
      if (!data) return res.status(404).json({ error: 'Distribution not found' });
      if (!data.lines.length) return res.status(400).json({ error: 'This distribution has no member lines.' });
      const logoBuf = fs.readFileSync(DEFAULT_LOGO);
      const zip = new JSZip(); const used = {};
      for (const line of data.lines) {
        const pdf = await buildNoticePdf(logoBuf, data.notice_config, noticeVars(data.fund_label, data.dist, line));
        let base = safeName(data.fund_label + ' - Distribution - ' + line.member) || 'Notice';
        if (used[base]) base = base + ' (' + (++used[base]) + ')'; else used[base] = 1;
        zip.file(base + '.pdf', pdf);
      }
      const content = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
      res.setHeader('Content-Type', 'application/zip');
      res.setHeader('Content-Disposition', 'attachment; filename="' + safeName(data.fund_label + ' - Distribution' + (data.dist.dist_date ? ' ' + data.dist.dist_date : '') + ' - Notices') + '.zip"');
      res.send(content);
    } catch (e) { res.status(500).json({ error: e.message || 'Notice bundle failed' }); }
  });

  // Settings (sending mailbox + test recipients) + prefilled notice wording.
  app.get('/api/entities/:eid/distributions-settings', auth, entAccess, roles, (req, res) => {
    const eid = parseInt(req.params.eid);
    const s = getSettings(eid);
    const creds = graphCredsForMailbox(s.from_mailbox);
    const last = db.prepare('SELECT notice_config FROM distributions WHERE entity_id = ? ORDER BY dist_number DESC, id DESC LIMIT 1').get(eid);
    let stored = {}; try { stored = JSON.parse((last && last.notice_config) || '{}'); } catch {}
    res.json({ ...s, from_tenant: creds.label, graph_configured: graphConfiguredForMailbox(s.from_mailbox), notice_config: mergeNoticeConfig(fundLabelFor(eid), stored) });
  });
  app.put('/api/entities/:eid/distributions-settings', auth, entAccess, roles, (req, res) => {
    const eid = parseInt(req.params.eid); const b = req.body || {}; const now = new Date().toISOString();
    db.prepare(`INSERT INTO dist_settings (entity_id, from_mailbox, from_name, test_recipients, updated_at) VALUES (?,?,?,?,?) ON CONFLICT(entity_id) DO UPDATE SET from_mailbox=excluded.from_mailbox, from_name=excluded.from_name, test_recipients=excluded.test_recipients, updated_at=excluded.updated_at`)
      .run(eid, (b.from_mailbox || '').trim() || DEFAULT_FROM_MAILBOX, (b.from_name || '').trim() || null, (b.test_recipients || '').trim() || null, now);
    res.json({ success: true });
  });

  // Member recipients: the fund's current member list (from the GL) joined to stored emails.
  app.get('/api/entities/:eid/distributions-recipients', auth, entAccess, roles, (req, res) => {
    try {
      const eid = parseInt(req.params.eid);
      if (!isDistributionEntity(eid)) return res.status(400).json({ error: 'Distributions are not configured for this entity.' });
      const calc = computeDistribution(computeBalances, eid, 0, req.query.as_of || null);
      const contacts = {};
      for (const c of db.prepare('SELECT member, email, cc_email, contact_name FROM dist_member_contacts WHERE entity_id = ?').all(eid)) contacts[c.member] = c;
      const rows = calc.lines.map((l) => ({ member: l.member, email: (contacts[l.member] && contacts[l.member].email) || '', cc_email: (contacts[l.member] && contacts[l.member].cc_email) || '', contact_name: (contacts[l.member] && contacts[l.member].contact_name) || '' }));
      res.json({ recipients: rows, missing: rows.filter((r) => !r.email).length });
    } catch (e) { res.status(400).json({ error: e.message }); }
  });
  app.put('/api/entities/:eid/distributions-recipients', auth, entAccess, roles, (req, res) => {
    const eid = parseInt(req.params.eid); const rows = Array.isArray(req.body.recipients) ? req.body.recipients : []; const now = new Date().toISOString();
    const up = db.prepare(`INSERT INTO dist_member_contacts (entity_id, member, email, cc_email, contact_name, updated_at) VALUES (?,?,?,?,?,?) ON CONFLICT(entity_id, member) DO UPDATE SET email=excluded.email, cc_email=excluded.cc_email, contact_name=excluded.contact_name, updated_at=excluded.updated_at`);
    db.transaction(() => { for (const r of rows) { if (!r.member) continue; up.run(eid, r.member, (r.email || '').trim() || null, (r.cc_email || '').trim() || null, (r.contact_name || '').trim() || null, now); } })();
    res.json({ success: true, saved: rows.length });
  });

  // Send notices: test mode (to reviewers) or a confirmed real send to members.
  app.post('/api/entities/:eid/distributions/:id/send', auth, entAccess, roles, async (req, res) => {
    try {
      const eid = parseInt(req.params.eid), id = parseInt(req.params.id);
      const data = loadDist(eid, id);
      if (!data) return res.status(404).json({ error: 'Distribution not found' });
      if (!data.lines.length) return res.status(400).json({ error: 'This distribution has no member lines.' });
      const b = req.body || {}; const settings = getSettings(eid);
      const fromMailbox = (b.from_mailbox || settings.from_mailbox || DEFAULT_FROM_MAILBOX).trim();
      if (!graphConfiguredForMailbox(fromMailbox)) { const c = graphCredsForMailbox(fromMailbox); return res.status(400).json({ error: c.label + ' email is not configured yet. Set ' + c.secretVar + ' (and the matching tenant/client IDs) in the CloudLedger environment, then try again.' }); }
      const logoBuf = fs.readFileSync(DEFAULT_LOGO);
      const subjectFor = (isTest) => (isTest ? '[TEST] ' : '') + data.fund_label + ' \u2014 Distribution Notice' + (data.dist.dist_date ? ' (' + formatLongDate(data.dist.dist_date) + ')' : '');
      if (b.test) {
        const list = (Array.isArray(b.recipients) && b.recipients.length ? b.recipients : splitEmails(settings.test_recipients)).map((s) => String(s).trim()).filter(Boolean);
        if (!list.length) return res.status(400).json({ error: 'Add at least one test recipient.' });
        const sample = (b.sample_member != null ? data.lines.find((l) => l.member === b.sample_member) : null) || data.lines[0];
        const vars = noticeVars(data.fund_label, data.dist, sample);
        const pdf = await buildNoticePdf(logoBuf, data.notice_config, vars);
        const out = await graphSendMail(fromMailbox, { to: list, subject: subjectFor(true), html: noticeEmailHtml(data.notice_config, vars), attachments: [{ filename: safeName(data.fund_label + ' - Distribution - ' + sample.member) + '.pdf', buffer: pdf }] });
        return res.json({ test: true, from: fromMailbox, to: list, ok: out.ok, error: out.ok ? null : out.reason });
      }
      if (!b.confirm) return res.status(400).json({ error: 'Confirmation required to send notices to members.' });
      const out = await performRealSend(eid, id, { members: b.members, cc_all: b.cc_all, from_mailbox: b.from_mailbox });
      if (out && out.error) return res.status(400).json({ error: out.error });
      res.json(out);
    } catch (e) { res.status(500).json({ error: e.message || 'Send failed' }); }
  });

  // Scheduled sends.
  app.post('/api/entities/:eid/distributions/:id/schedule-send', auth, entAccess, roles, (req, res) => {
    const eid = parseInt(req.params.eid), id = parseInt(req.params.id);
    const dist = db.prepare('SELECT id FROM distributions WHERE id=? AND entity_id=?').get(id, eid);
    if (!dist) return res.status(404).json({ error: 'Distribution not found' });
    const b = req.body || {};
    if (!b.send_at) return res.status(400).json({ error: 'send_at (ISO datetime) is required.' });
    const when = new Date(b.send_at);
    if (isNaN(when.getTime())) return res.status(400).json({ error: 'send_at is not a valid date.' });
    const now = new Date().toISOString();
    const info = db.prepare(`INSERT INTO dist_scheduled_sends (entity_id, dist_id, members, cc_all, send_at, status, created_at, created_by_name) VALUES (?,?,?,?,?,'pending',?,?)`)
      .run(eid, id, JSON.stringify(Array.isArray(b.members) ? b.members : null), JSON.stringify(Array.isArray(b.cc_all) ? b.cc_all : (b.cc_all ? [b.cc_all] : [])), when.toISOString(), now, (req.user && req.user.name) || null);
    res.json({ id: info.lastInsertRowid, send_at: when.toISOString(), status: 'pending' });
  });
  app.get('/api/entities/:eid/distributions-scheduled-sends', auth, entAccess, roles, (req, res) => {
    res.json({ scheduled: db.prepare('SELECT * FROM dist_scheduled_sends WHERE entity_id=? ORDER BY send_at DESC').all(parseInt(req.params.eid)) });
  });
  app.delete('/api/entities/:eid/distributions-scheduled-sends/:sid', auth, entAccess, roles, (req, res) => {
    const r = db.prepare("UPDATE dist_scheduled_sends SET status='canceled' WHERE id=? AND entity_id=? AND status='pending'").run(parseInt(req.params.sid), parseInt(req.params.eid));
    res.json({ success: true, canceled: r.changes });
  });
  if (!global.__distScheduler) {
    global.__distScheduler = setInterval(async () => {
      try {
        const due = db.prepare("SELECT * FROM dist_scheduled_sends WHERE status='pending' AND send_at <= ? ORDER BY send_at").all(new Date().toISOString());
        for (const row of due) {
          if (!db.prepare("UPDATE dist_scheduled_sends SET status='sending' WHERE id=? AND status='pending'").run(row.id).changes) continue;
          let members = null, ccAll = [];
          try { members = JSON.parse(row.members || 'null'); } catch {}
          try { ccAll = JSON.parse(row.cc_all || '[]'); } catch {}
          let out; try { out = await performRealSend(row.entity_id, row.dist_id, { members, cc_all: ccAll }); } catch (e) { out = { error: e.message || 'send threw' }; }
          db.prepare("UPDATE dist_scheduled_sends SET status=?, result=?, ran_at=? WHERE id=?").run(out && out.error ? 'error' : 'done', JSON.stringify(out || {}).slice(0, 4000), new Date().toISOString(), row.id);
        }
      } catch (e) {}
    }, 60000);
    if (global.__distScheduler.unref) global.__distScheduler.unref();
  }
}

module.exports = { registerDistributionRoutes, computeDistribution, allocate, buildNoticePdf, buildCalcWorkbook, defaultNoticeConfig, isDistributionEntity, DIST_FUNDS };
