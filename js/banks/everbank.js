// EverBank – ports of EverBank_parse_transactions.py (checking) and
// EverBank_interest_statement.py (Performance Savings).

import {
  statementDate, interestWorkbook, activityWorkbook, cmpDate, fmtDate, fmtMoney, round2, LONG_DATE_RE,
} from './common.js';

// ── Checking transactions ────────────────────────────────────────────────────
const MAX_DETAIL_LINES = 3;   // detail lines kept under each transaction

// "01-05 # POS Credit Purchase -75.00 9,814.33"   (amount may be ".87")
const TXN_RE = /^(\d{2})-(\d{2})\s+#?\s*(.+?)\s+(-?[\d,]*\.\d{2})\s+\$?([\d,]+\.\d{2})\s*$/;
const NUMBER_RE = /-?\$?[\d,]*\.\d{2}/g;

// Lines that are never transaction detail (headers, footers, summaries).
// The account holder's name is added per statement, read from the statement itself.
const NOISE_STARTS = [
  'Date Description', 'Statement of Account', 'Page', 'EverBank',
  'Interest paid YTD', 'Annual percentage', 'Interest-bearing',
  'Average balance', 'Interest earned', 'Total', 'this period',
];

// The account holder's name, as printed before the statement date on the line
// above "Days in stmt period:" (e.g. "JANE Q PUBLIC January 30, 2026").
function holderName(lines) {
  for (let i = 1; i < lines.length; i++) {
    if (!lines[i].includes('Days in stmt period')) continue;
    const m = LONG_DATE_RE.exec(lines[i - 1]);
    const name = m ? lines[i - 1].slice(0, m.index).trim() : '';
    return /^[A-Za-z][A-Za-z .,'&-]*[A-Za-z.]$/.test(name) ? name : null;
  }
  return null;
}

const toFloat = s => Number(s.replace('$', '').replace(/,/g, ''));

function parsePage(lines, stmtDt, isNoise) {
  const txns = [];
  let current = null;
  for (const line of lines) {
    if (!line) continue;
    if (line.includes('Beginning balance') || line.includes('Ending totals')) { current = null; continue; }

    const m = TXN_RE.exec(line);
    if (m) {
      const month = Number(m[1]), day = Number(m[2]);
      // A December entry on a January statement belongs to the prior year
      const year = month > stmtDt[1] ? stmtDt[0] - 1 : stmtDt[0];
      const amount = toFloat(m[4]);
      current = {
        Date: [year, month, day],
        Description: m[3].trim(),
        Details: [],
        Additions: amount >= 0 ? amount : null,
        Subtractions: amount < 0 ? -amount : null,
        Balance: toFloat(m[5]),
      };
      txns.push(current);
      continue;
    }

    if (current !== null && current.Details.length < MAX_DETAIL_LINES && !isNoise(line)) {
      current.Details.push(line);
    } else {
      current = null;   // past the detail block; stop collecting
    }
  }
  for (const t of txns) t.Details = t.Details.join(' | ');
  return txns;
}

function endingTotals(lines) {
  for (const line of lines) {
    if (!line.includes('Ending totals')) continue;
    const nums = (line.match(NUMBER_RE) || []).map(toFloat);
    const adds = nums.find(n => n >= 0);
    const subs = nums.find(n => n < 0);
    return [adds === undefined ? null : adds, subs === undefined ? null : -subs];
  }
  return [null, null];
}

export const everbankTransactions = {
  id: 'everbank-checking',
  title: 'Checking transactions',
  outputName: 'EverBank_statement_activity.xlsx',
  dedupe: true,
  process(docs, log) {
    const all = [];
    for (const { name, pages } of docs) {
      const pageLines = pages.map(p => p.lines);
      const allLines = pageLines.flat();
      const stmtDt = statementDate(allLines);
      if (!stmtDt) { log(`${name}: WARNING - statement date not found (skipped)`, 'warn'); continue; }

      // Lines starting with the holder's name (any capitalization) are not details
      const holder = holderName(allLines)?.toLowerCase();
      const isNoise = line => NOISE_STARTS.some(p => line.startsWith(p))
        || (holder && line.toLowerCase().startsWith(holder));

      // Parse page by page so page headers never attach to the prior transaction
      const txns = pageLines.flatMap(pl => parsePage(pl, stmtDt, isNoise));
      const [expAdd, expSub] = endingTotals(allLines);

      const adds = round2(txns.reduce((s, t) => s + (t.Additions || 0), 0));
      const subs = round2(txns.reduce((s, t) => s + (t.Subtractions || 0), 0));
      log(`${name} (${fmtDate(stmtDt)}): ${txns.length} transactions, additions ${fmtMoney(adds)}, subtractions ${fmtMoney(subs)}`);

      // Reconcile against the statement's own "Ending totals"
      if (expAdd !== null && Math.abs(adds - expAdd) > 0.005) log(`  WARNING - additions don't match statement (${fmtMoney(expAdd)})`, 'warn');
      if (expSub !== null && Math.abs(subs - expSub) > 0.005) log(`  WARNING - subtractions don't match statement (${fmtMoney(expSub)})`, 'warn');

      all.push(...txns);
    }
    all.sort((a, b) => cmpDate(a.Date, b.Date));   // stable: keeps statement order per day

    return {
      workbook: activityWorkbook(all, { details: true }),
      preview: {
        headers: ['Date', 'Description', 'Details', 'Additions', 'Subtractions', 'Balance'],
        money: [3, 4, 5],
        rows: all.map(t => [fmtDate(t.Date), t.Description, t.Details, t.Additions, t.Subtractions, t.Balance]),
      },
    };
  },
};

// ── Savings interest ─────────────────────────────────────────────────────────
// e.g. "Interest earned $244.34"
const INTEREST_RE = /Interest earned\s+(-?)\$?([\d,]+\.\d{2})/i;

function findInterest(lines) {
  for (const line of lines) {
    const m = INTEREST_RE.exec(line);
    if (m) {
      const amount = toFloat(m[2]);
      return m[1] === '-' ? -amount : amount;
    }
  }
  return null;
}

export const everbankInterest = {
  id: 'everbank-interest',
  title: 'Savings interest',
  outputName: 'EverBank_interest_summary.xlsx',
  dedupe: false,
  process(docs, log) {
    const rows = [];
    for (const { name, pages } of docs) {
      const lines = pages.flatMap(p => p.text.split('\n'));
      const date = statementDate(lines);
      const interest = findInterest(lines);
      if (date === null || interest === null) {
        log(`${name}: WARNING - date=${date ? fmtDate(date) : 'None'}, interest=${interest ?? 'None'} (skipped)`, 'warn');
        continue;
      }
      log(`${name}: ${fmtDate(date)}  ${fmtMoney(interest)}`);
      rows.push([date, interest]);
    }
    rows.sort((a, b) => cmpDate(a[0], b[0]));
    const total = rows.reduce((s, [, a]) => s + a, 0);
    log(`\n${rows.length} statements, total interest ${fmtMoney(total)}`, 'head');

    return {
      workbook: interestWorkbook(rows, ['Statement Date', 'Interest Earned'], [16, 16]),
      preview: { headers: ['Statement Date', 'Interest Earned'], money: [1], rows: rows.map(([d, a]) => [fmtDate(d), a]) },
    };
  },
};
