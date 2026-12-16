// ─── CLRF workpaper: Partners' Capital Account Statements (PCAP) ──────────────
//
// The per-investor "Statement of Changes in Capital" for County Line Rail Fund I,
// LP (CL entity 40) — one statement per investor, combined into a single
// deliverable, mirroring the fund administrator's PCAP package. Prepared like the
// other CLRF workpapers (gpfees.js / carryclawback.js): buildData -> render ->
// saveToWorkpapers, registered by index.js, located by findWorkpaper().
//
// ── Data model (fully reproducible from CL's GL; no external inputs) ──────────
// Every PCAP line is class-tagged in the fund's EQUITY accounts, because the
// fund administrator's per-investor allocations of net investment income/(loss),
// management fee, and unrealized change are posted to the GL as class-tagged
// entries in the accumulation accounts. So each investor's statement is that
// investor class's slice of the equity roll-forward, and it ties to the fund
// Statement of Changes in Partners' Capital by construction. Verified to the
// penny against the fund administrator's Q1-2026 PCAP (e.g. the 1999 Britta
// Biesecker Trust: beginning 489,642, ending 364,844).
//
// Line -> GL mapping (per investor class, per period):
//   Beginning capital        = all equity accounts, balance as of period start
//   Contributions            = credits to contribution accounts in CASH calls
//   Return of Capital        = debits to contribution accounts in CASH refunds (neg.)
//   Transfers of interest    = contribution-account moves in non-cash inter-class
//                              transfer entries (net zero fund-wide)
//   Waived development fees   = contribution-account moves in other non-cash entries
//   Syndication/offering     = movement of 370200
//   Net investment income/(loss) = movement of 390100 + 390120
//   Management fee           = movement of 390110
//   Change in unrealized     = movement of 390130 (frozen intra-year)
//   Ending (before carry)    = all equity accounts, balance as of period end
//   GP carried interest reallocation = 0 in a shortfall (opts.carryByClass hook)
// Contributions/refunds/transfers/waived are split by JE composition: a real
// capital call or refund touches cash; an inter-class transfer touches two
// investor classes' contribution accounts and no cash; a waived development fee
// is the remaining non-cash contribution movement. YTD = fiscal-year start ->
// as-of; ITD = inception -> as-of.
const path = require('path');
const fs = require('fs');
const ExcelJS = require('exceljs');

const FUND_EID = 40;

const CONTRIB_ACCTS = ['30100', '301100', '301200', '301300', '301800'];
const CONTRIB_SQL = CONTRIB_ACCTS.map((c) => "'" + c + "'").join(',');
const SYND_ACCTS = ['370200'];
const NETINV_ACCTS = ['390100', '390120']; // accum inc/exp + accum investment gain/loss
const MGMT_ACCTS = ['390110'];             // accum management fees
const UNREAL_ACCTS = ['390130'];           // accum unrealized gain/loss (frozen intra-year)
const EQUITY_ACCTS = [...CONTRIB_ACCTS, ...SYND_ACCTS, ...NETINV_ACCTS, ...MGMT_ACCTS, ...UNREAL_ACCTS, '390500'];

const r2 = (n) => Math.round((Number(n) || 0) * 100) / 100;

// Investors whose capital commitment grows with waived development fees. The
// commitment is a fixed base plus the balance of a contributed-capital account in
// another entity as of the statement date, so it moves with each new waived fee
// and each quarter's statement shows the figure as of that quarter end.
// Odyssey Holdings, LLC: base + SRN (entity 37) account 34014. The base is the
// 6/30/26 commitment (785,296.64) less the 34014 balance at that date (340,908.87).
const WAIVED_FEE_COMMITMENTS = [
  { investor: 'Odyssey Holdings, LLC', base: 444387.77, source_entity: 37, account: '34014' },
];
const isDate = (s) => /^\d{4}-\d{2}-\d{2}$/.test(String(s || ''));

// ── Whole-dollar footing (round once, then foot) ─────────────────────────────
// Amounts are carried in cents (and tie to the GL to the penny), but statements
// print in whole dollars. Rounding each line independently can break footing by
// $1 — e.g. commitment 78,300 less contributed 57,567 printing unfunded 20,734,
// which doesn't foot. These helpers round once and force the printed numbers to
// foot: derived lines are plugged from the rounded components, and the
// roll-forward's activity lines absorb the ±$1 residual (largest-remainder) so
// beginning + activity = ending while the GL-tied ending is unchanged.
const ACTIVITY_KEYS = ['contributions', 'returnOfCapital', 'transfers', 'waivedDevFees',
  'syndication', 'netInvestment', 'managementFee', 'unrealized'];
const whole = (v) => Math.round(Number(v) || 0);
// Round `values` to whole dollars summing exactly to `target`, placing the ±$1
// residual on the line(s) whose rounding was closest to flipping (in the needed
// direction). Never nudges a line that rounds to zero, so hidden zero lines stay
// hidden; falls back to the largest-magnitude line only if every line is zero.
function allocateWhole(values, target) {
  const rounded = values.map(whole);
  let residual = whole(target) - rounded.reduce((a, b) => a + b, 0);
  if (!residual) return rounded;
  const dir = residual > 0 ? 1 : -1;
  const order = values.map((v, i) => ({ i, frac: (Number(v) || 0) - rounded[i] }))
    .filter((x) => rounded[x.i] !== 0)
    .sort((a, b) => (dir > 0 ? b.frac - a.frac : a.frac - b.frac));
  const pool = order.length ? order
    : values.map((v, i) => ({ i })).sort((a, b) => Math.abs(Number(values[b.i]) || 0) - Math.abs(Number(values[a.i]) || 0));
  for (let k = 0; residual !== 0; k++) { rounded[pool[k % pool.length].i] += dir; residual -= dir; }
  return rounded;
}
// Whole-dollar roll-forward for one period column that foots:
//   beginning + Sum(activity) = endingBeforeCarry; + carryRealloc = ending.
// beginning / endingBeforeCarry / ending are controls (ending ties to the GL).
function footColumn(col) {
  const beginning = whole(col.beginning);
  const endingBeforeCarry = whole(col.endingBeforeCarry);
  const ending = whole(col.ending);
  const acts = allocateWhole(ACTIVITY_KEYS.map((k) => col[k]), endingBeforeCarry - beginning);
  const out = { beginning, endingBeforeCarry, ending, carryRealloc: ending - endingBeforeCarry };
  ACTIVITY_KEYS.forEach((k, i) => { out[k] = acts[i]; });
  return out;
}
// Whole-dollar commitment summary that foots: unfunded = commitment - contributed.
function footCommitment(inv) {
  const commitment = whole(inv.commitment), contributed = whole(inv.contributed);
  return { commitment, contributed, unfunded: commitment - contributed };
}

function resolveQuarter(quarterEnd) {
  if (!isDate(quarterEnd)) throw new Error('quarter_end must be a date in YYYY-MM-DD form');
  const [y, m, d] = quarterEnd.split('-').map(Number);
  const ENDS = { 3: 31, 6: 30, 9: 30, 12: 31 };
  if (!ENDS[m] || d !== ENDS[m]) {
    throw new Error('quarter_end must be a quarter end date: 03-31, 06-30, 09-30 or 12-31. Received ' + quarterEnd);
  }
  return {
    label: y + '-Q' + (m / 3), year: String(y), quarter: 'Q' + (m / 3), end: quarterEnd,
    year_start: y + '-01-01', prior_year_end: (y - 1) + '-12-31',
    quarter_start: y + ({ 3: '-01-01', 6: '-04-01', 9: '-07-01', 12: '-10-01' }[m]),
    quarter_begin: ({ 3: (y - 1) + '-12-31', 6: y + '-03-31', 9: y + '-06-30', 12: y + '-09-30' }[m]),
  };
}

// Sum helpers over a computeBalances() row set (rows carry balance/total_debit/
// total_credit; for equity accounts balance = credit - debit).
const inSet = (code, set) => set.includes(String(code));
const sumBal = (rows, set) => r2(rows.filter((r) => inSet(r.code, set)).reduce((s, r) => s + (Number(r.balance) || 0), 0));

// Split each investor class's contribution-account movement over a period into
// contributions / return of capital / transfers / waived development fees, by the
// composition of each journal entry. Returns { [class_id]: {...} }. `from` null
// means inception-to-`to`.
function classifyContributions(db, eid, from, to, gpSet) {
  const dateWhere = from ? 'je.date >= ? AND je.date <= ?' : 'je.date <= ?';
  const dateArgs = from ? [from, to] : [to];
  // Entry-level flags for every entry (in the window) that touches a contribution
  // account: does it move cash, and how many distinct investor classes does it
  // touch on the contribution accounts.
  const flags = db.prepare(
    "SELECT je.id AS id, "
    + "MAX(CASE WHEN jl.account_code LIKE '1002%' THEN 1 ELSE 0 END) AS has_cash, "
    + "COUNT(DISTINCT CASE WHEN jl.account_code IN (" + CONTRIB_SQL + ") THEN jl.class_id END) AS n_classes "
    + "FROM journal_entries je JOIN journal_lines jl ON jl.entry_id = je.id "
    + "WHERE je.entity_id = ? AND " + dateWhere + " "
    + "GROUP BY je.id "
    + "HAVING SUM(CASE WHEN jl.account_code IN (" + CONTRIB_SQL + ") THEN 1 ELSE 0 END) > 0"
  ).all(eid, ...dateArgs);
  const flagBy = new Map(flags.map((f) => [f.id, f]));
  // Per entry + class + transaction (line description) contribution credit/debit.
  // Netting at the transaction level lets a reclassification/true-up that posts
  // both a debit and a credit under one description collapse to its net effect,
  // instead of grossing up both the Contributions and Return-of-Capital lines.
  const rows = db.prepare(
    "SELECT jl.entry_id AS entry_id, jl.class_id AS class_id, jl.description AS descr, "
    + "SUM(jl.credit) AS cr, SUM(jl.debit) AS dr "
    + "FROM journal_entries je JOIN journal_lines jl ON jl.entry_id = je.id "
    + "WHERE je.entity_id = ? AND " + dateWhere + " AND jl.account_code IN (" + CONTRIB_SQL + ") "
    + "GROUP BY jl.entry_id, jl.class_id, jl.description"
  ).all(eid, ...dateArgs);
  // Net contribution-account movement per entry (across all classes), to tell an
  // inter-investor transfer (nets to zero) from a broad opening allocation.
  const entryNet = new Map();
  for (const r of rows) entryNet.set(r.entry_id, (entryNet.get(r.entry_id) || 0) + ((Number(r.cr) || 0) - (Number(r.dr) || 0)));
  // A real transfer of interest is a non-cash, net-zero move between a small
  // number of investor classes. The one-time opening-balance migration is also
  // non-cash and net-zero but distributes across many classes, so it is treated
  // as contributions/refunds (which is what it represents). A single-class
  // non-cash contribution move is a waived development fee.
  const TRANSFER_MAX_CLASSES = 8;
  const out = {};
  for (const r of rows) {
    const f = flagBy.get(r.entry_id) || { has_cash: 0, n_classes: 0 };
    const cr = Number(r.cr) || 0, dr = Number(r.dr) || 0;
    // Net the transaction (one line description within an entry) before splitting:
    // a reclassification/true-up posts both a debit and a credit under one
    // description; its net effect is a single contribution or return, not both.
    // Matches the fund administrator's net presentation (vs. grossing both lines).
    const net = cr - dr;
    const net0 = Math.abs(entryNet.get(r.entry_id) || 0) < 1;
    const o = out[r.class_id] || (out[r.class_id] = { contributions: 0, returnOfCapital: 0, transfers: 0, waivedDevFees: 0 });
    if (f.has_cash) { if (net >= 0) o.contributions += net; else o.returnOfCapital += net; }
    else if (net0 && f.n_classes >= 2 && f.n_classes <= TRANSFER_MAX_CLASSES) { o.transfers += net; }
    else if (f.n_classes <= 1) {
      // A non-cash single-class contribution move is a WAIVED DEVELOPMENT FEE only
      // for a GP/promote class (ties to SRN entity 37 acct 34014). The same move on
      // an LP class is a non-cash capital contribution (contribution-in-kind).
      if (gpSet && gpSet.has(Number(r.class_id))) { o.waivedDevFees += net; }
      else if (net >= 0) o.contributions += net; else o.returnOfCapital += net;
    }
    else if (net >= 0) o.contributions += net; else o.returnOfCapital += net;
  }
  for (const k of Object.keys(out)) {
    const o = out[k];
    o.contributions = r2(o.contributions); o.returnOfCapital = r2(o.returnOfCapital);
    o.transfers = r2(o.transfers); o.waivedDevFees = r2(o.waivedDevFees);
  }
  return out;
}

// One period column (YTD or ITD) for one investor class. `contribBreak` is the
// classified contribution split for this class/period (may be undefined -> zero).
function periodColumn(ctx, eid, classId, from, to, beginAsOf, carry, contribBreak) {
  const { computeBalances } = ctx;
  const move = computeBalances(eid, from ? { from, to, class_id: classId } : { to, class_id: classId });
  const beginning = beginAsOf ? sumBal(computeBalances(eid, { as_of: beginAsOf, class_id: classId }), EQUITY_ACCTS) : 0;
  const cb = contribBreak || { contributions: 0, returnOfCapital: 0, transfers: 0, waivedDevFees: 0 };
  const syndication = sumBal(move, SYND_ACCTS);
  const netInvestment = sumBal(move, NETINV_ACCTS);
  const managementFee = sumBal(move, MGMT_ACCTS);
  const unrealized = sumBal(move, UNREAL_ACCTS);
  const endingBeforeCarry = r2(beginning + cb.contributions + cb.returnOfCapital + cb.transfers + cb.waivedDevFees
    + syndication + netInvestment + managementFee + unrealized);
  const carryRealloc = r2(carry || 0);
  return {
    beginning, contributions: cb.contributions, returnOfCapital: cb.returnOfCapital,
    transfers: cb.transfers, waivedDevFees: cb.waivedDevFees,
    syndication, netInvestment, managementFee, unrealized,
    endingBeforeCarry, carryRealloc, ending: r2(endingBeforeCarry + carryRealloc),
  };
}

function buildData(ctx, quarter, opts = {}) {
  const { db, computeBalances } = ctx;
  const eid = opts.entity_id || FUND_EID;
  const ent = db.prepare('SELECT id, name FROM entities WHERE id = ?').get(eid);
  const classes = db.prepare('SELECT id, name, partner_type FROM dim_classes WHERE entity_id = ?').all(eid);
  const commitRows = db.prepare('SELECT class_id, commitment_amount FROM investor_commitments WHERE entity_id = ?').all(eid);
  const commitBy = {}; commitRows.forEach((c) => { commitBy[c.class_id] = r2(c.commitment_amount); });
  const waivedSrcBy = {};   // class_id -> source-account balance (inception-to-date waived fees)
  if (eid === FUND_EID) {
    for (const rule of WAIVED_FEE_COMMITMENTS) {
      const cls = classes.find((c) => c.name === rule.investor);
      if (!cls) continue;
      let bal = 0;
      try {
        const row = (computeBalances(rule.source_entity, { as_of: quarter.end }) || []).find((r) => String(r.code) === rule.account);
        bal = row ? Number(row.balance) || 0 : 0;
      } catch (e) { bal = 0; }
      // No balance found: keep the stored commitment rather than show the bare base.
      if (bal > 0) { commitBy[cls.id] = r2(rule.base + bal); waivedSrcBy[cls.id] = r2(bal); }
    }
  }
  // ── Date-effective transfers of interest (CLRF) ─────────────────────────────
  // A transfer of interest with a future/period effective date. Before the
  // effective date the transferor is still the member of record — it holds the
  // commitment and keeps its own statement, and the transferee does not yet
  // appear. On/after the effective date the interest folds into the transferee
  // (the roster fold below). The commitment's going-forward home is the transferee
  // in investor_commitments, so for a pre-effective as-of we move it back to the
  // transferor and zero the transferee here (the fund total stays unchanged).
  const DATED_TRANSFERS = (eid === FUND_EID) ? [
    { from: 'Greene 2000 Family Trust', to: '2000 Family Holdings LLC', effective: '2027-01-01', commitment: 1000000 },
  ] : [];
  const idByName = new Map(classes.map((c) => [c.name, c.id]));
  for (const t of DATED_TRANSFERS) {
    if (quarter.end >= t.effective) continue; // on/after: handled by the roster fold
    const fromId = idByName.get(t.from), toId = idByName.get(t.to);
    if (fromId == null || toId == null) continue;
    commitBy[fromId] = r2((commitBy[fromId] || 0) + t.commitment);
    commitBy[toId] = r2((commitBy[toId] || 0) - t.commitment);
  }
  const carryBy = opts.carryByClass || {};
  const gpSet = new Set(classes.filter((c) => String(c.partner_type || '').toUpperCase() === 'GP').map((c) => Number(c.id)));

  // Classify contribution activity once per period (all classes).
  const ytdContrib = classifyContributions(db, eid, quarter.year_start, quarter.end, gpSet);
  const itdContrib = classifyContributions(db, eid, null, quarter.end, gpSet);
  // Current-quarter split (for the quarter-only PCAP schedule and the two-period
  // Statement of Changes). For Q1 the quarter == the year, so reuse ytdContrib.
  const isQ1 = quarter.quarter === 'Q1';
  const qContrib = isQ1 ? ytdContrib : classifyContributions(db, eid, quarter.quarter_start, quarter.end, gpSet);

  const investors = [];
  for (const c of classes) {
    const carry = (c.id in carryBy) ? carryBy[c.id] : 0;
    const ytd = periodColumn(ctx, eid, c.id, quarter.year_start, quarter.end, quarter.prior_year_end, carry, ytdContrib[c.id]);
    const itd = periodColumn(ctx, eid, c.id, null, quarter.end, null, carry, itdContrib[c.id]);
    const q = isQ1 ? ytd : periodColumn(ctx, eid, c.id, quarter.quarter_start, quarter.end, quarter.quarter_begin, carry, qContrib[c.id]);
    const commitment = commitBy[c.id] || 0;
    // Skip classes with no economic presence (a stray tag, an emptied transfer).
    if (Math.abs(itd.ending) < 0.005 && Math.abs(itd.contributions) < 0.005 && commitment === 0) continue;
    // Contributed capital = ITD net contribution-account balance (calls net of refunds/transfers).
    const contributed = sumBal(computeBalances(eid, { to: quarter.end, class_id: c.id }), CONTRIB_ACCTS);
    const unfunded = r2(commitment - contributed);
    investors.push({
      class_id: c.id, name: c.name,
      partner_type: String(c.partner_type || '').toUpperCase() === 'GP' ? 'GP' : 'LP',
      commitment, contributed, unfunded,
      pct_contributed: commitment ? contributed / commitment : 0,
      pct_unfunded: commitment ? unfunded / commitment : 0,
      ytd, itd, q,
    });
  }
  // Inception-to-date waived development fees for these investors are the source
  // account's balance. Fees waived before the fund ledger tagged them separately
  // sit in Contributions there, so move that portion from Contributions to
  // Waived development fees in the inception-to-date column (ending unchanged).
  for (const inv of investors) {
    const src = waivedSrcBy[inv.class_id];
    if (!src) continue;
    const delta = r2(src - inv.itd.waivedDevFees);
    if (Math.abs(delta) < 0.005) continue;
    inv.itd.waivedDevFees = src;
    inv.itd.contributions = r2(inv.itd.contributions - delta);
  }

  // ── Roster corrections & transfer-of-interest presentation ──────────────────
  // Merge renamed/stray classes into their surviving investor (source folded into
  // target, source dropped), and present transfers of interest within
  // Contributions (no separate 'Transfers of interest' line). Merging a transferor
  // into its transferee nets that transfer to zero automatically, so the surviving
  // investor shows the interest as ordinary contributions and totals still foot.
  const MERGE = {
    'James Bloomingdale': 'James and Natalie Bloomingdale',
    'Terminal Refrigerating & Warehousing Corp.': 'Palmatum HR Illiquid, LLC',
  };
  const MCOLS = ['ytd', 'itd', 'q'];
  const MFIELDS = ['beginning', 'contributions', 'returnOfCapital', 'transfers', 'waivedDevFees',
    'syndication', 'netInvestment', 'managementFee', 'unrealized', 'endingBeforeCarry', 'carryRealloc', 'ending'];
  // opts.noMerge keeps every investor class as its own row and preserves the
  // Transfers-of-interest line (for the FS Partners' Capital Accounts schedule,
  // which lists the full un-merged roster). The PCAP statements merge/fold.
  if (!opts.noMerge) {
    // Include date-effective transfers whose effective date has arrived as of this
    // period end; before then the transferor keeps its own statement (handled above).
    const activeMerge = Object.assign({}, MERGE);
    for (const t of DATED_TRANSFERS) { if (quarter.end >= t.effective) activeMerge[t.from] = t.to; }
    const byName = new Map(investors.map((i) => [i.name, i]));
    for (const [srcName, tgtName] of Object.entries(activeMerge)) {
      const src = byName.get(srcName); if (!src) continue;
      const tgt = byName.get(tgtName);
      if (tgt) {
        for (const col of MCOLS) for (const f of MFIELDS) tgt[col][f] = r2((tgt[col][f] || 0) + (src[col][f] || 0));
        tgt.commitment = r2(tgt.commitment + src.commitment);
        tgt.contributed = r2(tgt.contributed + src.contributed);
      }
      const ix = investors.indexOf(src); if (ix >= 0) investors.splice(ix, 1);
      byName.delete(srcName);
    }
    // Fold transfers of interest into Contributions everywhere (removes the line).
    for (const i of investors) for (const col of MCOLS) {
      if (i[col].transfers) { i[col].contributions = r2(i[col].contributions + i[col].transfers); i[col].transfers = 0; }
    }
  }
  // Recompute unfunded / percentages for any merged target.
  for (const i of investors) {
    i.unfunded = r2(i.commitment - i.contributed);
    i.pct_contributed = i.commitment ? i.contributed / i.commitment : 0;
    i.pct_unfunded = i.commitment ? i.unfunded / i.commitment : 0;
  }
  investors.sort((a, b) => (a.partner_type === b.partner_type ? 0 : a.partner_type === 'LP' ? -1 : 1)
    || String(a.name).localeCompare(String(b.name)));

  const sumCol = (key, sub) => r2(investors.reduce((s, i) => s + (i[key][sub] || 0), 0));
  const totCols = (key) => ({
    beginning: sumCol(key, 'beginning'), contributions: sumCol(key, 'contributions'),
    returnOfCapital: sumCol(key, 'returnOfCapital'), transfers: sumCol(key, 'transfers'),
    waivedDevFees: sumCol(key, 'waivedDevFees'), syndication: sumCol(key, 'syndication'),
    netInvestment: sumCol(key, 'netInvestment'), managementFee: sumCol(key, 'managementFee'),
    unrealized: sumCol(key, 'unrealized'), ending: sumCol(key, 'ending'),
  });
  const totals = {
    count: investors.length, ytd: totCols('ytd'), itd: totCols('itd'), q: totCols('q'),
    commitment: r2(investors.reduce((s, i) => s + i.commitment, 0)),
    contributed: r2(investors.reduce((s, i) => s + i.contributed, 0)),
  };

  // Fund investment income for the period (per-investor allocation happens in the
  // PCAP render, pro-rata to each investor's net loss so the column foots).
  const revSum = (from, to) => r2(computeBalances(eid, { from, to }).filter((r) => r.type === 'Revenue').reduce((s, r) => s + (Number(r.balance) || 0), 0));
  const investmentIncome = { ytd: revSum(quarter.year_start, quarter.end), q: isQ1 ? null : revSum(quarter.quarter_start, quarter.end) };
  if (investmentIncome.q === null) investmentIncome.q = investmentIncome.ytd;
  return { quarter, entity_id: eid, entity_name: ent ? ent.name : ('entity ' + eid), investors, totals, investmentIncome };
}

// ─── Workbook ────────────────────────────────────────────────────────────────
const MONEY = '$#,##0.00;($#,##0.00);-';
const PCT = '0.00%';
const NAVY = 'FF1F3864';
const HDR_FONT = { name: 'Arial', size: 9, bold: true, color: { argb: 'FFFFFFFF' } };
const F = (o = {}) => Object.assign({ name: 'Arial', size: 10 }, o);
const SF = (o = {}) => Object.assign({ name: 'Times New Roman', size: 10 }, o);
const SUM_MONEY = '_($* #,##0.00_);_($* (#,##0.00);_($* -??_);_(@_)';
const THIN = { style: 'thin' };
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July',
  'August', 'September', 'October', 'November', 'December'];
const spellQuarterEnd = (end) => { const [y, m, d] = String(end).split('-').map(Number); return MONTHS[m - 1] + ' ' + d + ', ' + y; };

function headerRow(ws, rowNum, labels, widths) {
  const row = ws.getRow(rowNum);
  labels.forEach((t, i) => {
    const c = row.getCell(i + 1);
    c.value = t; c.font = HDR_FONT;
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
    c.alignment = { horizontal: 'center', wrapText: true, vertical: 'bottom' };
  });
  if (widths) widths.forEach((w, i) => { ws.getColumn(i + 1).width = w; });
}

// Statement lines in display order. Zero-only optional lines (transfers, waived
// development fees, carried-interest reallocation) are hidden per investor when
// zero, matching the administrator's per-investor cards.
const STMT_LINES = [
  { key: 'beginning', label: 'Beginning capital balance', always: true },
  { key: 'contributions', label: 'Contributions', always: true },
  { key: 'returnOfCapital', label: 'Return of Capital', always: true },
  { key: 'transfers', label: 'Transfers of interest', always: false },
  { key: 'waivedDevFees', label: 'Waived development fees', always: false },
  { key: 'syndication', label: 'Syndication/offering costs', always: true },
  { key: 'netInvestment', label: 'Net investment income/(loss)', always: true },
  { key: 'managementFee', label: 'Management fee', always: true },
  { key: 'unrealized', label: 'Change in unrealized appreciation/(depreciation) on investments', always: true },
  { key: 'endingBeforeCarry', label: 'Ending capital balance (Before General Partner carried interest reallocation)', rule: true },
  { key: 'carryRealloc', label: 'General Partner carried interest reallocation', always: true },
  { key: 'ending', label: 'Ending capital balance', bold: true, rule: true },
];

function buildWorkbook(data) {
  const q = data.quarter;
  const wb = new ExcelJS.Workbook();
  wb.creator = 'CloudLedger'; wb.created = new Date();

  // ── 1. PCAP Summary — matrix of all investors (YTD), for review/tie-out ──────
  const sm = wb.addWorksheet('PCAP Summary', { views: [{ state: 'frozen', xSplit: 1, ySplit: 4, showGridLines: false }] });
  sm.getCell('A1').value = data.entity_name + ' — Partners’ Capital Accounts (Statement of Changes in Capital)';
  sm.getCell('A1').font = F({ size: 12, bold: true });
  sm.getCell('A2').value = 'For the Quarter Ended ' + spellQuarterEnd(q.end) + ' (year-to-date). These amounts are not to be used for income tax purposes.';
  sm.getCell('A2').font = F({ size: 9, italic: true });
  const cols = ['Investor', 'Type', 'Commitment', 'Contributed', 'Unfunded',
    'Beginning', 'Contributions', 'Return of Capital', 'Transfers', 'Waived Dev Fees',
    'Syndication', 'Net Investment Inc/(Loss)', 'Management Fee', 'Chg Unrealized',
    'GP Carry Realloc', 'Ending'];
  headerRow(sm, 4, cols, [34, 6, 15, 15, 14, 15, 14, 15, 13, 13, 12, 16, 13, 13, 13, 15]);
  const numCols = ['C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P'];
  let r = 5;
  const put = (row, col, v, fmt) => { const c = sm.getCell(col + row); c.value = v; if (fmt) c.numFmt = fmt; c.font = F(); };
  for (const inv of data.investors) {
    sm.getCell('A' + r).value = inv.name; sm.getCell('A' + r).font = F();
    sm.getCell('B' + r).value = inv.partner_type; sm.getCell('B' + r).font = F();
    const y = inv.ytd;
    const vals = [inv.commitment, inv.contributed, inv.unfunded, y.beginning, y.contributions,
      y.returnOfCapital, y.transfers, y.waivedDevFees, y.syndication, y.netInvestment,
      y.managementFee, y.unrealized, y.carryRealloc, y.ending];
    vals.forEach((v, i) => put(r, numCols[i], v, MONEY));
    r++;
  }
  // Totals row
  const t = data.totals; const tr = sm.getRow(r);
  tr.getCell(1).value = 'Total — ' + t.count + ' investors'; tr.getCell(1).font = F({ bold: true });
  const tvals = { C: t.commitment, D: t.contributed, E: r2(t.commitment - t.contributed),
    F: t.ytd.beginning, G: t.ytd.contributions, H: t.ytd.returnOfCapital, I: t.ytd.transfers,
    J: t.ytd.waivedDevFees, K: t.ytd.syndication, L: t.ytd.netInvestment, M: t.ytd.managementFee,
    N: t.ytd.unrealized, O: r2(data.investors.reduce((s, i) => s + i.ytd.carryRealloc, 0)), P: t.ytd.ending };
  Object.entries(tvals).forEach(([col, v]) => { const c = tr.getCell(col); c.value = v; c.numFmt = MONEY; c.font = F({ bold: true }); c.border = { top: THIN, bottom: { style: 'double' } }; });

  // ── 2. Investor Statements — one card per investor (YTD + ITD), page-broken ──
  const st = wb.addWorksheet('Investor Statements', { views: [{ showGridLines: false }] });
  st.getColumn(1).width = 2; st.getColumn(2).width = 58; st.getColumn(3).width = 20; st.getColumn(4).width = 20;
  let R = 1;
  const sfCell = (row, col, v, o = {}) => { const c = st.getCell(col + row); c.value = v; c.font = SF(o); return c; };
  const sfMoney = (row, col, v, o = {}) => { const c = st.getCell(col + row); c.value = v; c.numFmt = SUM_MONEY; c.font = SF(o); return c; };
  const sfPct = (row, col, v) => { const c = st.getCell(col + row); c.value = v; c.numFmt = PCT; c.font = SF(); return c; };
  data.investors.forEach((inv, idx) => {
    const top = R;
    const title = (text, o = {}) => { const c = st.getCell('B' + R); c.value = text; c.font = SF(Object.assign({ bold: true }, o)); c.alignment = { horizontal: 'center' }; st.mergeCells('B' + R + ':D' + R); R++; };
    title(data.entity_name, { size: 11 });
    title('Statement of Changes in Capital');
    sfCell(R, 'B', 'For the Quarter Ended ' + spellQuarterEnd(q.end), { italic: true }).alignment = { horizontal: 'center' }; st.mergeCells('B' + R + ':D' + R); R++;
    sfCell(R, 'B', 'These amounts are not to be used for income tax purposes', { italic: true, size: 9 }).alignment = { horizontal: 'center' }; st.mergeCells('B' + R + ':D' + R); R += 2;
    sfCell(R, 'B', 'Investor: ' + inv.name, { bold: true }); R++;
    sfCell(R, 'B', inv.partner_type === 'GP' ? 'General Partner' : 'Limited Partner', { size: 9, italic: true }); R += 2;

    // Commitment summary
    sfCell(R, 'B', 'Capital Commitment Summary', { bold: true }); sfCell(R, 'D', 'Amount', { bold: true }).alignment = { horizontal: 'right' }; R++;
    sfCell(R, 'B', 'Capital Commitment'); sfPct(R, 'C', 1); sfMoney(R, 'D', inv.commitment); R++;
    sfCell(R, 'B', 'Contributed capital'); sfPct(R, 'C', -inv.pct_contributed); sfMoney(R, 'D', -inv.contributed); R++;
    sfCell(R, 'B', 'Unfunded commitment'); sfPct(R, 'C', inv.pct_unfunded); sfMoney(R, 'D', inv.unfunded);
    ['B', 'C', 'D'].forEach((c) => { st.getCell(c + R).border = { top: THIN }; }); R += 2;

    // Capital summary (YTD + ITD)
    sfCell(R, 'B', 'Capital Summary', { bold: true });
    sfCell(R, 'C', 'Year-to-Date', { bold: true }).alignment = { horizontal: 'right' };
    sfCell(R, 'D', 'Inception-to-Date', { bold: true }).alignment = { horizontal: 'right' }; R++;
    for (const line of STMT_LINES) {
      const vy = inv.ytd[line.key], vi = inv.itd[line.key];
      if (!line.always && !line.rule && Math.abs(vy) < 0.005 && Math.abs(vi) < 0.005) continue;
      sfCell(R, 'B', line.label, line.bold ? { bold: true } : {});
      sfMoney(R, 'C', vy, line.bold ? { bold: true } : {});
      sfMoney(R, 'D', vi, line.bold ? { bold: true } : {});
      if (line.rule) ['C', 'D'].forEach((c) => { st.getCell(c + R).border = { top: THIN }; });
      if (line.key === 'ending') ['C', 'D'].forEach((c) => { st.getCell(c + R).border = { top: THIN, bottom: { style: 'double' } }; });
      R++;
    }
    R += 1;
    sfCell(R, 'B', 'No Assurance Provided.', { italic: true, size: 9 }); R += 1;
    sfCell(R, 'B', 'Contact: countylinerail via CloudLedger', { size: 8, italic: true, color: { argb: 'FF808080' } }); R += 1;
    st.getRow(top).addPageBreak && st.getRow(top).addPageBreak();
    // Page break after each investor except the last.
    if (idx < data.investors.length - 1) { st.getRow(R).addPageBreak(); R += 2; }
  });

  // ── 3. Notes & Sources ───────────────────────────────────────────────────────
  const nt = wb.addWorksheet('Notes & Sources'); nt.getColumn(1).width = 118;
  const notes = [
    ['CLRF Partners’ Capital Account Statements (PCAP) — ' + q.label, F({ size: 12, bold: true })],
    ['No Assurance Provided. Weaver remains responsible for the official financial statements.', F({ size: 9, italic: true })],
    ['', F()],
    ['Each investor statement is that investor class’s slice of the CLRF equity roll-forward, sourced entirely from the general ledger (entity ' + data.entity_id + ') by class tag. It ties to the fund Statement of Changes in Partners’ Capital by construction.', F()],
    ['', F()],
    ['Line sources (per investor class, per period): Beginning/Ending = all equity accounts (' + EQUITY_ACCTS.join(', ') + '); Contributions = credits and Return of Capital = debits to the contribution accounts (' + CONTRIB_ACCTS.join(', ') + ') in cash capital calls/refunds; Transfers of interest = non-cash inter-class contribution moves; Waived development fees = other non-cash contribution moves; Syndication = 370200; Net investment income/(loss) = 390100 + 390120; Management fee = 390110; Change in unrealized = 390130 (held constant intra-year per the annual valuation).', F()],
    ['', F()],
    ['Contributions / Return of Capital / Transfers / Waived development fees are separated by journal-entry composition: a real capital call or refund settles in cash; an inter-class transfer moves capital between two investor classes with no cash; a waived development fee is a non-cash contribution.', F()],
    ['', F()],
    ['Year-to-Date = ' + q.year_start + ' through ' + q.end + '. Inception-to-Date = fund inception through ' + q.end + '.', F()],
    ['', F()],
    ['Tie-out (' + q.label + ', YTD): ' + data.totals.count + ' investors; contributions $' + data.totals.ytd.contributions.toLocaleString('en-US', { minimumFractionDigits: 2 }) + '; ending partners’ capital $' + data.totals.ytd.ending.toLocaleString('en-US', { minimumFractionDigits: 2 }) + ' (ties to the fund Statement of Changes in Partners’ Capital).', F()],
  ];
  let nr = 1;
  for (const [text, font] of notes) { const c = nt.getCell('A' + nr); c.value = text; c.font = font; c.alignment = { wrapText: true }; nr++; }

  return wb;
}

// ── Persistence + routes (mirror gpfees.js / carryclawback.js). ───────────────
const folderFor = (quarter) => 'Workpapers/Partners’ Capital Accounts/' + quarter.year + '/' + quarter.quarter;
const fileNameFor = (quarter) => 'CLRF_PCAP_Statements_' + quarter.label + '.pdf';

function saveToWorkpapers(ctx, eid, quarter, buf, who, opts = {}) {
  const { db, workpapersDir } = ctx;
  const folder = folderFor(quarter);
  const original = opts.fileName || fileNameFor(quarter);
  const mime = opts.mime || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const parts = folder.split('/');
  const ins = db.prepare('INSERT OR IGNORE INTO entity_folders (entity_id, folder_path, created_by, created_at) '
    + "VALUES (?, ?, ?, datetime('now'))");
  for (let i = 1; i <= parts.length; i++) ins.run(eid, parts.slice(0, i).join('/'), who);
  const prior = db.prepare('SELECT id, stored_filename FROM entity_files WHERE entity_id = ? AND folder_path = ? '
    + 'AND original_name = ?').all(eid, folder, original);
  for (const p of prior) {
    try { fs.unlinkSync(path.join(workpapersDir, String(eid), p.stored_filename)); } catch (e) { /* already gone */ }
    db.prepare('DELETE FROM entity_files WHERE id = ?').run(p.id);
  }
  const dir = path.join(workpapersDir, String(eid));
  fs.mkdirSync(dir, { recursive: true });
  const stored = Date.now() + '_' + Math.floor(Math.random() * 1e6) + '_' + original.replace(/[^A-Za-z0-9._-]/g, '_');
  fs.writeFileSync(path.join(dir, stored), buf);
  db.prepare('INSERT INTO entity_files (entity_id, folder_path, stored_filename, original_name, size, mime_type, '
    + "uploaded_by, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, datetime('now'))")
    .run(eid, folder, stored, original, buf.length, mime, who);
  return { folder_path: folder, original_name: original, replaced: prior.length };
}

function findWorkpaper(ctx, eid, quarterEnd) {
  const quarter = resolveQuarter(quarterEnd);
  const row = ctx.db.prepare('SELECT * FROM entity_files WHERE entity_id = ? AND folder_path = ? '
    + 'AND original_name = ? ORDER BY id DESC LIMIT 1').get(eid, folderFor(quarter), fileNameFor(quarter));
  if (!row) return null;
  return Object.assign({}, row, { quarter, abs_path: path.join(ctx.workpapersDir, String(eid), row.stored_filename) });
}

// ── Per-investor PCAP statements as a PDF (fund-administrator card format) ─────
// One "Statement of Changes in Capital" card per investor (commitment summary +
// year-to-date and inception-to-date roll-forward via STMT_LINES), matching the
// administrator's per-investor package. Sourced entirely from buildData().
async function renderStatementsPdf(data, opts = {}) {
  const { PDFDocument, StandardFonts, rgb, PDFString } = require('pdf-lib');
  const q = data.quarter;
  const fundName = opts.fundName || data.entity_name || 'County Line Rail Fund';
  const pdf = await PDFDocument.create();
  const reg = await pdf.embedFont(StandardFonts.TimesRoman);
  const bold = await pdf.embedFont(StandardFonts.TimesRomanBold);
  const ital = await pdf.embedFont(StandardFonts.TimesRomanItalic);
  let logo = null;
  try { logo = await pdf.embedPng(fs.readFileSync(path.join(__dirname, 'assets', 'clr-logo.png'))); } catch (e) { logo = null; }
  const W = 612, PH = 792, mL = 72, mR = 72, RIGHT = W - mR;
  const cYTD = RIGHT - 100, cITD = RIGHT;
  const money = (v) => { const n = Math.round(Number(v) || 0); if (n === 0) return '-'; const s = Math.abs(n).toLocaleString('en-US'); return n < 0 ? '(' + s + ')' : s; };
  const pctf = (f) => ((Number(f) || 0) * 100).toFixed(2) + '%';
  const ctr = (page, txt, y, font, size) => { const w = font.widthOfTextAtSize(txt, size); page.drawText(txt, { x: (W - w) / 2, y, size, font }); };
  const rt = (page, txt, xR, y, font, size) => { const w = font.widthOfTextAtSize(txt, size); page.drawText(txt, { x: xR - w, y, size, font }); };
  const rule = (page, x0, x1, y) => page.drawLine({ start: { x: x0, y }, end: { x: x1, y }, thickness: 0.5, color: rgb(0.2, 0.2, 0.2) });
  const invs = (data.investors || []).slice().sort((a, b) => (a.partner_type === b.partner_type ? 0 : a.partner_type === 'LP' ? -1 : 1) || String(a.name).localeCompare(String(b.name)));
  const invsRender = (opts.limit && opts.limit > 0) ? invs.slice(0, opts.limit) : invs;
  for (const inv of invsRender) {
    const page = pdf.addPage([W, PH]);
    let y = PH - 60;
    if (logo) {
      const lw = 80, lh = lw * (logo.height / logo.width);
      page.drawImage(logo, { x: (W - lw) / 2, y: PH - 26 - lh, width: lw, height: lh });
      y = PH - 26 - lh - 20;
    }
    ctr(page, fundName, y, bold, 13.75); y -= 24;
    ctr(page, 'STATEMENT OF CHANGES IN CAPITAL', y, bold, 11); y -= 15;
    ctr(page, 'For the Quarter Ended ' + spellQuarterEnd(q.end), y, reg, 10); y -= 13;
    ctr(page, 'These amounts are not to be used for income tax purposes', y, ital, 9); y -= 34;
    page.drawText('Investor Name: ' + inv.name, { x: mL, y, size: 10, font: bold }); y -= 28;
    page.drawText('Capital Commitment Summary', { x: mL, y, size: 10, font: bold });
    rt(page, 'Amount', cITD, y, bold, 10); y -= 16;
    const fc = footCommitment(inv);
    const crows = [['Capital Commitment', 1, fc.commitment], ['Contributed capital', -(inv.pct_contributed || 0), -fc.contributed], ['Unfunded commitment', inv.pct_unfunded || 0, fc.unfunded]];
    crows.forEach((rw, i) => {
      if (i === 2) { rule(page, cYTD - 48, cYTD, y + 11); rule(page, cITD - 64, cITD, y + 11); }   // single rule above the total (% and Amount)
      page.drawText(rw[0], { x: mL + 10, y, size: 10, font: reg });
      rt(page, pctf(rw[1]), cYTD, y, reg, 10);
      rt(page, money(rw[2]), cITD, y, reg, 10);
      if (i === 2) { rule(page, cYTD - 48, cYTD, y - 3); rule(page, cYTD - 48, cYTD, y - 5); rule(page, cITD - 64, cITD, y - 3); rule(page, cITD - 64, cITD, y - 5); }  // double rule below the total (% and Amount)
      y -= 16;
    });
    y -= 24;
    page.drawText('Capital Summary', { x: mL, y, size: 10, font: bold });
    rt(page, 'Year-to-Date', cYTD, y, bold, 9);
    rt(page, 'Inception-to-Date', cITD, y, bold, 9); y -= 16;
    const fy = footColumn(inv.ytd), fi = footColumn(inv.itd);
    for (const line of STMT_LINES) {
      const vy = fy[line.key], vi = fi[line.key];
      if (!line.always && !line.rule && Math.abs(vy || 0) < 0.5 && Math.abs(vi || 0) < 0.5) continue;
      const f = line.bold ? bold : reg;
      if (line.rule) { rule(page, cYTD - 64, cYTD, y + 11); rule(page, cITD - 64, cITD, y + 11); }   // single rule above (two segments, per column)
      let ls = 9;
      while (ls > 6.5 && (mL + 10 + f.widthOfTextAtSize(line.label, ls)) > (cYTD - 66)) ls -= 0.5;
      page.drawText(line.label, { x: mL + 10, y, size: ls, font: f });
      rt(page, money(vy), cYTD, y, f, 10);
      rt(page, money(vi), cITD, y, f, 10);
      if (line.key === 'ending') { rule(page, cYTD - 64, cYTD, y - 3); rule(page, cYTD - 64, cYTD, y - 5); rule(page, cITD - 64, cITD, y - 3); rule(page, cITD - 64, cITD, y - 5); }   // double rule below (two segments, per column)
      y -= 16;
    }
    // Contact information, bottom-left of the page
    const cy = 100;
    page.drawText('Contact Information:', { x: mL, y: cy, size: 10, font: reg });
    rule(page, mL, mL + reg.widthOfTextAtSize('Contact Information:', 10), cy - 2);
    const eLbl = 'Email: ';
    page.drawText(eLbl, { x: mL, y: cy - 16, size: 10, font: reg });
    const eX = mL + reg.widthOfTextAtSize(eLbl, 10);
    const email = 'countylinerail@Weaver.com';
    const eW = reg.widthOfTextAtSize(email, 10);
    page.drawText(email, { x: eX, y: cy - 16, size: 10, font: reg, color: rgb(0, 0, 0.8) });
    page.drawLine({ start: { x: eX, y: cy - 18 }, end: { x: eX + eW, y: cy - 18 }, thickness: 0.5, color: rgb(0, 0, 0.8) });
    try {
      const linkAnnot = pdf.context.register(pdf.context.obj({
        Type: 'Annot', Subtype: 'Link', Rect: [eX, cy - 18, eX + eW, cy - 5], Border: [0, 0, 0],
        A: pdf.context.obj({ Type: 'Action', S: 'URI', URI: PDFString.of('mailto:countylinerail@Weaver.com') }),
      }));
      page.node.addAnnot(linkAnnot);
    } catch (e) { /* link annotation optional */ }
  }
  return await pdf.save();
}

function registerPcapRoutes(app, ctx) {
  const { auth, requireEntityAccess, requireRole } = ctx;
  app.post('/api/workpapers/pcap/:entity_id/generate', auth, requireEntityAccess('entity_id'),
    requireRole('Admin', 'Accountant'), async (req, res) => {
      try {
        const eid = Number(req.params.entity_id);
        const body = req.body || {};
        const quarter = resolveQuarter(body.quarter_end || '');
        const who = (req.user && (req.user.email || req.user.name)) || 'system';
        const data = buildData(ctx, quarter, { entity_id: eid, carryByClass: body.carry_by_class || null });
        const ent = ctx.db.prepare('SELECT name FROM entities WHERE id = ?').get(eid);
        const legal = { 'County Line Rail Fund': 'County Line Rail Fund I, LP' };
        const fundName = (ent && legal[ent.name]) || (ent && ent.name) || 'County Line Rail Fund I, LP';
        const buf = Buffer.from(await renderStatementsPdf(data, { fundName }));
        const saved = saveToWorkpapers(ctx, eid, quarter, buf, who, { mime: 'application/pdf' });
        res.setHeader('Content-Type', 'application/pdf');
        res.setHeader('Content-Disposition', 'attachment; filename="' + saved.original_name + '"');
        res.setHeader('X-PCAP-Summary', JSON.stringify({
          quarter: quarter.label, saved_to: saved.folder_path + '/' + saved.original_name, replaced: saved.replaced,
          investors: data.totals.count, ytd_contributions: data.totals.ytd.contributions,
          ytd_ending: data.totals.ytd.ending, commitment: data.totals.commitment,
        }).replace(/[^\x20-\x7E]/g, ' '));
        res.send(buf);
      } catch (e) {
        res.status(400).json({ error: e.message });
      }
    });

  // Per-investor PCAP statements as a PDF (Reports > PCAP Statements).
  app.get('/api/entities/:eid/pcap-statements.pdf', auth, requireEntityAccess(), requireRole('Admin', 'Accountant'), async (req, res) => {
    try {
      const eid = Number(req.params.eid);
      const asOf = req.query && req.query.as_of;
      if (!asOf || !/^\d{4}-\d{2}-\d{2}$/.test(asOf)) return res.status(400).json({ error: 'as_of (YYYY-MM-DD) is required' });
      const quarter = resolveQuarter(asOf);
      const ent = ctx.db.prepare('SELECT name FROM entities WHERE id = ?').get(eid);
      const legal = { 'County Line Rail Fund': 'County Line Rail Fund I, LP' };
      const fundName = (ent && legal[ent.name]) || (ent && ent.name) || 'County Line Rail Fund I, LP';
      const data = buildData(ctx, quarter, { entity_id: eid });
      const limit = (req.query && req.query.limit) ? Number(req.query.limit) : null;
      const bytes = await renderStatementsPdf(data, { fundName, limit });
      const fname = 'CLRF_PCAP_Statements_' + quarter.label + '.pdf';
      res.setHeader('Content-Type', 'application/pdf');
      res.setHeader('Content-Disposition', 'attachment; filename="' + fname + '"');
      res.send(Buffer.from(bytes));
    } catch (e) {
      res.status(400).json({ error: e.message });
    }
  });
}

module.exports = { resolveQuarter, buildData, buildWorkbook, periodColumn, classifyContributions,
  saveToWorkpapers, findWorkpaper, registerPcapRoutes, renderStatementsPdf, FUND_EID, EQUITY_ACCTS,
  allocateWhole, footColumn, footCommitment, ACTIVITY_KEYS };
