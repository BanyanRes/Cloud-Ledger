#!/usr/bin/env node
// CloudLedger - monthly Time Allocation "send for signature" automation.
//
// On the first business day of the month it (1) generates the just-closed
// month's Time Allocation reports with the same runReport() the runner uses,
// then (2) emails Jimmy's PDF to Dianne (Ben's EA), cc Ben + Jimmy, asking for
// Ben's signature. Generation is local (synced folder + Excel); the email goes
// out through Outlook desktop (scripts/ta-outlook-send.ps1) because the M365
// connector cannot attach files.
//
// Scheduled to run daily; it no-ops unless today is the first business day
// (weekends + US federal holidays skipped) and it has not already sent that
// month (state file). The signed reply is filed separately by ta-file-signed.ps1.
//
// Usage:
//   node time-allocation-autosend.js            # scheduled: gate + idempotency
//   node time-allocation-autosend.js --draft    # build an Outlook DRAFT (no send)
//   node time-allocation-autosend.js --force     # ignore the date gate / idempotency
//   node time-allocation-autosend.js --month 2026-12-31   # a specific month-end
//   node time-allocation-autosend.js --no-generate        # use the existing PDF

const fs = require('fs');
const os = require('os');
const path = require('path');
const { execFileSync } = require('child_process');

const MON = ['January', 'February', 'March', 'April', 'May', 'June', 'July',
  'August', 'September', 'October', 'November', 'December'];
const MON3 = MON.map((m) => m.slice(0, 3));
const pad2 = (n) => String(n).padStart(2, '0');

const RECIPIENTS = {
  to: 'Dianne@banyanres.com',
  cc: 'bbrosseau@banyanres.com;JYun@banyanres.com',
  from: 'JYun@banyanres.com',
};
const BODY = "Hi Dianne,\r\n\r\nI need Ben's signature on this.\r\n\r\nThanks.";

const HOME = path.join(os.homedir(), '.cloudledger');
const STATE_FILE = path.join(HOME, 'ta-autosend-state.json');
const LIB = 'Accounting - Documents';
const BASE = ['General', '2. Monthly Time Allocation'];

// ── args ────────────────────────────────────────────────────────────────────
const args = process.argv.slice(2);
const has = (f) => args.includes(f);
const val = (f) => { const i = args.indexOf(f); return i >= 0 ? args[i + 1] : null; };
const DRAFT = has('--draft');
const FORCE = has('--force');
const NOGEN = has('--no-generate');
const MONTH_ARG = val('--month');

function log(m) {
  const line = new Date().toISOString().slice(0, 19).replace('T', ' ') + '  ' + m;
  console.log(line);
  try { fs.mkdirSync(HOME, { recursive: true }); fs.appendFileSync(path.join(HOME, 'ta-autosend.log'), line + '\n'); } catch (e) { /* ignore */ }
}

// ── US federal holidays (with observed shifting) ─────────────────────────────
function nthWeekday(y, m, weekday, n) { // m 0-based, weekday 0=Sun; n=1..5
  let count = 0;
  for (let d = 1; d <= 31; d++) {
    const dt = new Date(y, m, d);
    if (dt.getMonth() !== m) break;
    if (dt.getDay() === weekday && ++count === n) return dt;
  }
  return null;
}
function lastWeekday(y, m, weekday) {
  let last = null;
  for (let d = 1; d <= 31; d++) {
    const dt = new Date(y, m, d);
    if (dt.getMonth() !== m) break;
    if (dt.getDay() === weekday) last = dt;
  }
  return last;
}
function observed(dt) { // federal "in lieu of" rule: Sat->Fri, Sun->Mon
  const wd = dt.getDay();
  if (wd === 6) return new Date(dt.getFullYear(), dt.getMonth(), dt.getDate() - 1);
  if (wd === 0) return new Date(dt.getFullYear(), dt.getMonth(), dt.getDate() + 1);
  return dt;
}
function holidaySet(y) {
  const fixed = [[0, 1], [5, 19], [6, 4], [10, 11], [11, 25]]; // New Year, Juneteenth, July 4, Veterans, Christmas
  const list = fixed.map(([m, d]) => observed(new Date(y, m, d)));
  // New Year's observed can fall on Dec 31 of prior year; also add next year's for late-Dec checks
  list.push(observed(new Date(y + 1, 0, 1)));
  list.push(nthWeekday(y, 0, 1, 3));   // MLK (3rd Mon Jan)
  list.push(nthWeekday(y, 1, 1, 3));   // Presidents (3rd Mon Feb)
  list.push(lastWeekday(y, 4, 1));     // Memorial (last Mon May)
  list.push(nthWeekday(y, 8, 1, 1));   // Labor (1st Mon Sep)
  list.push(nthWeekday(y, 9, 1, 2));   // Columbus (2nd Mon Oct)
  list.push(nthWeekday(y, 10, 4, 4));  // Thanksgiving (4th Thu Nov)
  const set = new Set();
  list.forEach((dt) => { if (dt) set.add(dt.getFullYear() + '-' + pad2(dt.getMonth() + 1) + '-' + pad2(dt.getDate())); });
  return set;
}
function isBusinessDay(dt, hol) {
  const wd = dt.getDay();
  if (wd === 0 || wd === 6) return false;
  const key = dt.getFullYear() + '-' + pad2(dt.getMonth() + 1) + '-' + pad2(dt.getDate());
  return !hol.has(key);
}
function firstBusinessDay(y, m) { // m 0-based
  const hol = holidaySet(y);
  for (let d = 1; d <= 31; d++) {
    const dt = new Date(y, m, d);
    if (dt.getMonth() !== m) break;
    if (isBusinessDay(dt, hol)) return dt;
  }
  return null;
}

// ── month-end helpers ────────────────────────────────────────────────────────
function lastDayOfPrevMonth(today) {
  return new Date(today.getFullYear(), today.getMonth(), 0); // day 0 = last day of prev month
}
function parseIso(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || '');
  if (!m) throw new Error('bad --month (want YYYY-MM-DD): ' + s);
  return new Date(+m[1], +m[2] - 1, +m[3]);
}

// ── runner config (local report root) ────────────────────────────────────────
function localRoot() {
  const cfg = path.join(HOME, 'runner.json');
  const j = JSON.parse(fs.readFileSync(cfg, 'utf8'));
  if (!j.local_root) throw new Error('runner.json has no local_root');
  return j.local_root;
}

function readState() { try { return JSON.parse(fs.readFileSync(STATE_FILE, 'utf8')); } catch (e) { return {}; } }
function writeState(s) { try { fs.mkdirSync(HOME, { recursive: true }); fs.writeFileSync(STATE_FILE, JSON.stringify(s, null, 2)); } catch (e) { /* ignore */ } }

async function main() {
  const now = new Date();

  // Target month-end
  let monthEnd = MONTH_ARG ? parseIso(MONTH_ARG) : lastDayOfPrevMonth(now);
  const explicit = !!MONTH_ARG;
  const y = monthEnd.getFullYear();
  const monIdx = monthEnd.getMonth();
  const iso = y + '-' + pad2(monIdx + 1) + '-' + pad2(monthEnd.getDate());
  const monthFull = MON[monIdx], monthAbbr = MON3[monIdx];

  // Date gate (skip for explicit --month or --force)
  if (!explicit && !FORCE) {
    const fbd = firstBusinessDay(now.getFullYear(), now.getMonth());
    const isFbd = fbd && fbd.getDate() === now.getDate();
    if (!isFbd) { log('Not the first business day of the month (' + (fbd ? fbd.toDateString() : '?') + '); nothing to do.'); return; }
  }

  // Idempotency (skip for draft/force)
  const state = readState();
  if (!DRAFT && !FORCE && state.lastSentMonthEnd === iso) {
    log('Already sent ' + monthFull + ' ' + y + ' (' + iso + '); nothing to do.'); return;
  }

  process.env.CC_LOCAL_ROOT = localRoot();
  const outDir = path.join(process.env.CC_LOCAL_ROOT, LIB, ...BASE, String(y));
  const pdf = path.join(outDir, monthFull + ' ' + y + ' Portfolio Company Time Allocation - Jimmy Yun.pdf');

  // Generate
  if (!NOGEN) {
    log('Generating Time Allocation reports for ' + monthFull + ' ' + y + ' ...');
    const ta = require(path.join(__dirname, '..', 'server', 'timeallocation'));
    await ta.runReport(iso, {}, (line) => log('  gen: ' + line));
  }

  if (!fs.existsSync(pdf)) throw new Error('report PDF not found after generate: ' + pdf);
  const sz = fs.statSync(pdf).size;
  if (sz < 10 * 1024) throw new Error('report PDF suspiciously small (' + sz + ' bytes): ' + pdf);
  log('PDF ready (' + sz + ' bytes): ' + pdf);

  // Compose + send via Outlook
  const subject = monthAbbr + ' ' + y + ' Time Allocation';
  const bodyFile = path.join(os.tmpdir(), 'ta_body_' + Date.now() + '.txt');
  fs.writeFileSync(bodyFile, BODY, 'utf8');
  const ps1 = path.join(__dirname, 'ta-outlook-send.ps1');
  const psArgs = ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', ps1,
    '-To', RECIPIENTS.to, '-Cc', RECIPIENTS.cc, '-Subject', subject,
    '-BodyFile', bodyFile, '-Attachment', pdf, '-FromSmtp', RECIPIENTS.from];
  if (DRAFT) psArgs.push('-DraftOnly');
  try {
    const out = execFileSync('powershell.exe', psArgs, { encoding: 'utf8', timeout: 120000, windowsHide: true });
    log('outlook: ' + String(out).trim());
  } finally { try { fs.unlinkSync(bodyFile); } catch (e) { /* ignore */ } }

  if (!DRAFT) { state.lastSentMonthEnd = iso; state.lastSentAt = new Date().toISOString(); writeState(state); }
  log(DRAFT ? 'Draft created.' : 'Sent for signature.');
}

main().catch((e) => { log('ERROR ' + (e && e.message || e)); process.exit(1); });
