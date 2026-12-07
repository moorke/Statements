// M1 Finance – ports of M1_parse_transactions.py and M1_interest_statement.py
// (High-Yield Savings).

import { interestWorkbook, activityWorkbook, isoDate, cmpDate, fmtDate, fmtMoney, round2 } from './common.js';

// ── Transactions ─────────────────────────────────────────────────────────────
// "2026-01-02 Transfer to linked bank -$25.00"
const TXN_RE = /^(\d{4}-\d{2}-\d{2})\s+(.+?)\s+(-?)\$([\d,]+\.\d{2})\s*$/;
const MONEY = String.raw`(-?)\$([\d,]+\.\d{2})`;

const money = (sign, digits) => {
  const v = Number(digits.replace(/,/g, ''));
  return sign === '-' ? -v : v;
};
const escRe = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

// Dollar amount following a Summary label, e.g. "Interest Paid $44.77".
function summaryValue(text, label) {
  const m = new RegExp(escRe(label) + String.raw`[^$\-\n]*` + MONEY).exec(text);
  return m ? money(m[1], m[2]) : null;
}

function parseStatement(pages) {
  const lines = pages.flatMap(p => p.lines);
  const text = lines.join('\n');

  const period = /Statement Period:\s*(\d{4}\/\d{2}\/\d{2})\s*-\s*(\d{4}\/\d{2}\/\d{2})/.exec(text);
  const stmtEnd = period ? isoDate(period[2]) : null;

  const s = {
    begin: summaryValue(text, 'Beginning Balance as of'),
    deposits: summaryValue(text, 'Deposits and Other Credits'),
    interest: summaryValue(text, 'Interest Paid'),
    withdraw: summaryValue(text, 'Withdrawals and Other Debits'),
    end: summaryValue(text, 'Ending Balance as of'),
  };

  const txns = [];
  let balance = s.begin ?? 0;
  for (const line of lines) {
    const m = TXN_RE.exec(line);
    if (!m) continue;
    const amount = money(m[3], m[4]);
    balance = round2(balance + amount);
    txns.push({
      Date: isoDate(m[1]),
      Description: m[2].trim(),
      Additions: amount >= 0 ? amount : null,
      Subtractions: amount < 0 ? -amount : null,
      Balance: s.begin !== null ? balance : null,
    });
  }
  return { stmtEnd, txns, s };
}

export const m1Transactions = {
  id: 'm1-transactions',
  title: 'Transactions',
  outputName: 'M1_statement_activity.xlsx',
  dedupe: true,
  process(docs, log) {
    const all = [];
    for (const { name, pages } of docs) {
      const { stmtEnd, txns, s } = parseStatement(pages);
      if (!txns.length) { log(`${name}: WARNING - no transactions found (skipped)`, 'warn'); continue; }

      const adds = round2(txns.reduce((t, x) => t + (x.Additions || 0), 0));
      const subs = round2(txns.reduce((t, x) => t + (x.Subtractions || 0), 0));
      log(`${name} (${stmtEnd ? fmtDate(stmtEnd) : 'None'}): ${txns.length} transactions, additions ${fmtMoney(adds)}, subtractions ${fmtMoney(subs)}`);

      // Reconcile against the statement's Summary section
      if (s.deposits !== null && s.interest !== null) {
        const expAdd = round2(s.deposits + s.interest);
        if (Math.abs(adds - expAdd) > 0.005) log(`  WARNING - additions don't match statement (${fmtMoney(expAdd)})`, 'warn');
      }
      if (s.withdraw !== null && Math.abs(subs - Math.abs(s.withdraw)) > 0.005) {
        log(`  WARNING - subtractions don't match statement (${fmtMoney(Math.abs(s.withdraw))})`, 'warn');
      }
      const lastBal = txns[txns.length - 1].Balance;
      if (s.end !== null && lastBal !== null && Math.abs(lastBal - s.end) > 0.005) {
        log(`  WARNING - running balance ${fmtMoney(lastBal)} doesn't match ending balance ${fmtMoney(s.end)}`, 'warn');
      }
      all.push(...txns);
    }
    all.sort((a, b) => cmpDate(a.Date, b.Date));   // stable: keeps statement order per day

    return {
      workbook: activityWorkbook(all, { details: false }),
      preview: {
        headers: ['Date', 'Description', 'Additions', 'Subtractions', 'Balance'],
        money: [2, 3, 4], sumCols: [2, 3],
        rows: all.map(t => [fmtDate(t.Date), t.Description, t.Additions, t.Subtractions, t.Balance]),
      },
    };
  },
};

// ── Interest ─────────────────────────────────────────────────────────────────
// e.g. "2026-01-31 Interest application $44.77"
const INTEREST_RE = /(\d{4}-\d{2}-\d{2})\s+Interest application\s+(-?)\$([\d,]+\.\d{2})/gi;

function findInterest(text) {
  return [...(text || '').matchAll(INTEREST_RE)].map(m => [isoDate(m[1]), money(m[2], m[3])]);
}

// Page 2 (the Activity page) first; if the layout shifted, search every page.
function parseInterest(pages) {
  if (pages.length >= 2) {
    const found = findInterest(pages[1].text);
    if (found.length) return found;
  }
  return pages.flatMap(p => findInterest(p.text));
}

export const m1Interest = {
  id: 'm1-interest',
  title: 'Interest',
  outputName: 'M1_interest_summary.xlsx',
  dedupe: false,
  process(docs, log) {
    const rows = [];
    for (const { name, pages } of docs) {
      const found = parseInterest(pages);
      if (!found.length) log(`${name}: WARNING - no 'Interest application' line found`, 'warn');
      for (const [d, a] of found) log(`${name}: ${fmtDate(d)}  ${fmtMoney(a)}`);
      rows.push(...found);
    }
    rows.sort((a, b) => cmpDate(a[0], b[0]));
    const total = rows.reduce((s, [, a]) => s + a, 0);
    log(`\n${rows.length} interest entries, total ${fmtMoney(total)}`, 'head');

    return {
      workbook: interestWorkbook(rows, ['Date', 'Amount'], [14, 16]),
      preview: { headers: ['Date', 'Amount'], money: [1], rows: rows.map(([d, a]) => [fmtDate(d), a]), sumCols: [1] },
    };
  },
};
