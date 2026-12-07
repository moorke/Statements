// Helpers shared by the bank modules.

import { Workbook, C, font, CENTER, CENTER_WRAP, LEFT, RIGHT, xlDate } from '../xlsx-writer.js';

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July',
  'August', 'September', 'October', 'November', 'December'];

// e.g. "February 27, 2026"
export const LONG_DATE_RE = new RegExp(`(${MONTHS.join('|')})\\s+(\\d{1,2}),\\s+(\\d{4})`);

// Dates are kept as [year, month, day].
export function longDate(m) {
  return [Number(m[3]), MONTHS.indexOf(m[1]) + 1, Number(m[2])];
}
export function isoDate(s) {               // "2026-01-31" or "2026/01/31"
  const [y, m, d] = s.split(/[-/]/).map(Number);
  return [y, m, d];
}
export const cmpDate = (a, b) => (a[0] - b[0]) || (a[1] - b[1]) || (a[2] - b[2]);
export const fmtDate = d => `${d[0]}-${String(d[1]).padStart(2, '0')}-${String(d[2]).padStart(2, '0')}`;
export const fmtMoney = n => (n < 0 ? '-$' : '$') + Math.abs(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
export const round2 = n => Math.round(n * 100) / 100;

// The date on the line above "Days in stmt period:" (or on that line).
export function statementDate(lines) {
  for (let i = 0; i < lines.length; i++) {
    if (!lines[i].includes('Days in stmt period')) continue;
    for (const cand of [i > 0 ? lines[i - 1] : '', lines[i]]) {
      const m = LONG_DATE_RE.exec(cand);
      if (m) return longDate(m);
    }
  }
  return null;
}

// Date / amount rows plus a live SUM total – the "interest_summary.xlsx" layout.
export function interestWorkbook(rows, headers, widths) {
  const wb = new Workbook();
  const ws = wb.addSheet('Interest');
  ws.width('A', widths[0]); ws.width('B', widths[1]);

  headers.forEach((h, i) =>
    ws.set(1, i + 1, h, { font: font({ bold: true, color: C.WHITE }), fill: C.DARK_BLUE, align: CENTER, border: true }));
  ws.height(1, 20);

  let r = 2;
  rows.forEach(([date, amount], i) => {
    const bg = i % 2 === 0 ? C.LIGHT_GRAY : C.WHITE;
    ws.set(r, 1, xlDate(...date), { numFmt: 'yyyy-mm-dd', font: font({ color: '444444' }), fill: bg, align: LEFT, border: true });
    ws.set(r, 2, amount, { numFmt: '$#,##0.00', font: font({ color: C.GREEN_TXT }), fill: bg, align: RIGHT, border: true });
    r++;
  });

  ws.set(r, 1, 'Total', { font: font({ bold: true }), align: LEFT, border: true });
  ws.set(r, 2, rows.length ? { formula: `SUM(B2:B${r - 1})` } : 0,
    { numFmt: '$#,##0.00', font: font({ bold: true }), align: RIGHT, border: true });

  ws.freeze = 'A2';
  return wb;
}

// Date / Description / [Details] / Additions / Subtractions / Balance with a
// totals row – the checking/savings "statement_activity.xlsx" layout.
export function activityWorkbook(transactions, { details }) {
  const wb = new Workbook();
  const ws = wb.addSheet('Account Activity');
  const headers = details
    ? ['Date', 'Description', 'Details', 'Additions', 'Subtractions', 'Balance']
    : ['Date', 'Description', 'Additions', 'Subtractions', 'Balance'];
  const widths = details ? [12, 26, 70, 14, 14, 14] : [12, 46, 14, 14, 14];
  const addCol = details ? 4 : 3;
  const textCols = details ? [2, 3] : [2];
  const last = String.fromCharCode(64 + headers.length);

  headers.forEach((h, i) => {
    ws.width(String.fromCharCode(65 + i), widths[i]);
    ws.set(1, i + 1, h, { font: font({ bold: true, color: C.WHITE }), fill: C.DARK_BLUE, align: CENTER_WRAP, border: true });
  });
  ws.height(1, 20);

  let r = 2;
  transactions.forEach((tx, i) => {
    const bg = i % 2 === 0 ? C.LIGHT_GRAY : C.WHITE;
    const values = details
      ? [tx.Date, tx.Description, tx.Details, tx.Additions, tx.Subtractions, tx.Balance]
      : [tx.Date, tx.Description, tx.Additions, tx.Subtractions, tx.Balance];
    values.forEach((val, j) => {
      const col = j + 1;
      const base = { fill: bg, border: true };
      if (col === 1) ws.set(r, col, xlDate(...val), { ...base, numFmt: 'yyyy-mm-dd', font: font({ color: '444444' }), align: LEFT });
      else if (textCols.includes(col)) ws.set(r, col, val, { ...base, font: font(), align: LEFT });
      else {
        let f = font();
        if (col === addCol) f = font({ bold: val !== null, color: C.GREEN_TXT });
        else if (col === addCol + 1) f = font({ bold: val !== null, color: C.RED_TXT });
        ws.set(r, col, val, { ...base, numFmt: '$#,##0.00', align: RIGHT, font: f });
      }
    });
    ws.height(r, 16);
    r++;
  });

  ws.set(r, 1, 'Total', { font: font({ bold: true }), border: true });
  for (const col of [addCol, addCol + 1]) {
    const L = String.fromCharCode(64 + col);
    ws.set(r, col, transactions.length ? { formula: `SUM(${L}2:${L}${r - 1})` } : 0,
      { numFmt: '$#,##0.00', font: font({ bold: true }), align: RIGHT, border: true });
  }

  ws.freeze = 'A2';
  ws.autoFilter = `A1:${last}${Math.max(r - 1, 1)}`;
  return wb;
}
