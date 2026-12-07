// Axos Bank – port of Axos_parse_statement.py
// Transactions from the "Basic Business Checking" activity section. Word
// x-positions tell Credits (x < 530) from Debits (x >= 530).

import { Workbook, C, font, CENTER_WRAP, LEFT, RIGHT } from '../xlsx-writer.js';

const AMOUNT_RE = /^\$[\d,]+\.\d{2}$/;
const DATE_RE = /^\d{2}\/\d{2}$/;
const CREDIT_MAX_X = 530;

function parseTransactions(pages) {
  const transactions = [];

  for (const { words } of pages) {
    if (!words.length) continue;

    // Activity block: from the "Date Description" header row to "Ending Balance"
    let dateHeaderY = null, endingBalanceY = null;
    words.forEach((w, i) => {
      const next = words[i + 1];
      if (w.text === 'Date' && w.x0 < 80 && next && next.text === 'Description') dateHeaderY = w.top;
      if (w.text === 'Ending' && next && next.text === 'Balance') endingBalanceY = w.top;
    });
    if (dateHeaderY === null || endingBalanceY === null) continue;

    // Group the block's words into rows by rounded y coordinate
    const rows = new Map();
    for (const w of words) {
      if (!(w.top > dateHeaderY && w.top < endingBalanceY)) continue;
      const y = Math.round(w.top / 2) * 2;
      if (!rows.has(y)) rows.set(y, []);
      rows.get(y).push(w);
    }

    let curDate = null, curDesc = [], curCredit = '', curDebit = '';
    const flush = () => {
      if (curDate) transactions.push({ Date: curDate, Description: curDesc.join(' '), Credits: curCredit, Debits: curDebit });
    };
    const amount = w => {
      const val = Number(w.text.replace('$', '').replace(/,/g, ''));
      if (w.x0 < CREDIT_MAX_X) curCredit = val; else curDebit = val;
    };

    for (const y of [...rows.keys()].sort((a, b) => a - b)) {
      const row = rows.get(y).sort((a, b) => a.x0 - b.x0);
      if (DATE_RE.test(row[0].text)) {
        flush();
        curDate = row[0].text;
        curDesc = [];
        const rowText = row.slice(1).map(w => w.text).join(' ');
        if (rowText.toLowerCase().includes('autopaybus chase credit')) { curDate = null; continue; }
        curCredit = ''; curDebit = '';
        for (const w of row.slice(1)) {
          if (AMOUNT_RE.test(w.text)) amount(w); else curDesc.push(w.text);
        }
      } else {
        // Continuation row: only amounts are used; the first description line is enough.
        for (const w of row) if (AMOUNT_RE.test(w.text)) amount(w);
      }
    }
    flush();
  }
  return transactions;
}

function buildExcel(byPdf) {
  const wb = new Workbook();
  const ws = wb.addSheet('Account Activity');
  ws.width('A', 10); ws.width('B', 46); ws.width('C', 14); ws.width('D', 14);

  ['Date', 'Description', 'Credits', 'Debits'].forEach((h, i) =>
    ws.set(1, i + 1, h, { font: font({ bold: true, color: C.WHITE }), fill: C.DARK_BLUE, align: CENTER_WRAP, border: true }));
  ws.height(1, 20);

  let r = 2;
  for (const txns of byPdf) {
    txns.forEach((tx, i) => {
      const bg = i % 2 === 0 ? C.LIGHT_GRAY : C.WHITE;
      ws.set(r, 1, tx.Date, { font: font({ color: '444444' }), fill: bg, align: LEFT, border: true });
      ws.set(r, 2, tx.Description, { font: font(), fill: bg, align: LEFT, border: true });
      const cr = tx.Credits !== '' ? tx.Credits : null;
      const db = tx.Debits !== '' ? tx.Debits : null;
      ws.set(r, 3, cr, { font: font({ bold: !!tx.Credits, color: tx.Credits ? C.GREEN_TXT : '000000' }), fill: bg, align: RIGHT, border: true, numFmt: '$#,##0.00' });
      ws.set(r, 4, db, { font: font({ bold: !!tx.Debits, color: tx.Debits ? C.RED_TXT : '000000' }), fill: bg, align: RIGHT, border: true, numFmt: '$#,##0.00' });
      ws.height(r, 16);
      r++;
    });
  }
  return wb;
}

export default {
  id: 'axos',
  title: 'Statement activity',
  outputName: 'Axos_statement_activity.xlsx',
  dedupe: false,
  process(docs, log) {
    const byPdf = [];
    for (const { name, pages } of docs) {
      const txns = parseTransactions(pages);
      byPdf.push(txns);
      log(`${name}: ${txns.length} transactions found`, txns.length ? '' : 'warn');
    }
    const all = byPdf.flat();
    return {
      workbook: buildExcel(byPdf),
      preview: {
        headers: ['Date', 'Description', 'Credits', 'Debits'],
        money: [2, 3],
        rows: all.map(t => [t.Date, t.Description, t.Credits === '' ? null : t.Credits, t.Debits === '' ? null : t.Debits]),
      },
    };
  },
};
