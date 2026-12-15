'use strict';
// Shared account-code cell formatter for Excel reports.
//
// Account codes render as integers: no thousands separator, 0 decimals,
// negatives in parentheses — Format Cells = Number, 0 decimals, no 1000
// separator, (1234). Excel number format: '0_);(0)'.
//
// Codes that are not purely numeric (e.g. hyphenated statement-line codes
// like 11020-000) cannot be numbers, so they stay literal text ('@').
const ACCT_CODE_FMT = '0_);(0)';

// Write an account code into `cell` with the standard format. Any font,
// alignment or fill the caller sets before/after this call is preserved.
function setAcctCode(cell, code) {
  const s = code == null ? '' : String(code);
  if (/^\d+$/.test(s)) {
    cell.value = Number(s);
    cell.numFmt = ACCT_CODE_FMT;
  } else {
    cell.value = s;
    cell.numFmt = '@';
  }
  return cell;
}

module.exports = { ACCT_CODE_FMT, setAcctCode };
