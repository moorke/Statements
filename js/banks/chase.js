// Chase – port of chase_parse_statement.py (Southwest Rapid Rewards card)
// Transactions from ACCOUNT ACTIVITY; automatic payments are left out.

import { Workbook, C, font, CENTER_WRAP, LEFT, RIGHT } from '../xlsx-writer.js';

function parseAccountActivity(text) {
  const txRe = /^(\d{2}\/\d{2})\s+(.+?)\s+(-?[\d,]+\.\d{2})$/gm;
  const transactions = [];
  for (const m of text.matchAll(txRe)) {
    const desc = m[2].trim();
    if (desc.toLowerCase().includes('automatic payment')) continue;
    transactions.push({ Date: m[1].trim(), Description: desc, Amount: Number(m[3].replace(/,/g, '')) });
  }
  return transactions;
}

function buildExcel(byPdf) {
  const wb = new Workbook();
  const ws = wb.addSheet('Account Activity');
  ws.width('A', 10); ws.width('B', 50); ws.width('C', 16);

  ['Date', 'Description', 'Amount ($)'].forEach((h, i) =>
    ws.set(1, i + 1, h, { font: font({ bold: true, color: C.WHITE }), fill: C.DARK_BLUE, align: CENTER_WRAP, border: true }));
  ws.height(1, 20);

  let r = 2;
  for (const txns of byPdf) {
    txns.forEach((tx, i) => {
      const bg = i % 2 === 0 ? C.LIGHT_GRAY : C.WHITE;
      const amtColor = tx.Amount < 0 ? C.GREEN_TXT : '003087';
      ws.set(r, 1, tx.Date, { font: font({ color: '444444' }), fill: bg, align: LEFT, border: true });
      ws.set(r, 2, tx.Description, { font: font(), fill: bg, align: LEFT, border: true });
      ws.set(r, 3, tx.Amount, { font: font({ bold: true, color: amtColor }), fill: bg, align: RIGHT, border: true,
        numFmt: '$#,##0.00_);[Red]($#,##0.00)' });
      ws.height(r, 16);
      r++;
    });
  }
  return wb;
}

export default {
  id: 'chase',
  title: 'Account activity',
  outputName: 'Chase_statement_activity.xlsx',
  dedupe: false,
  process(docs, log) {
    const byPdf = [];
    for (const { name, pages } of docs) {
      const txns = parseAccountActivity(pages.map(p => p.text).join('\n'));
      byPdf.push(txns);
      log(`${name}: ${txns.length} transactions found`, txns.length ? '' : 'warn');
    }
    return {
      workbook: buildExcel(byPdf),
      preview: {
        headers: ['Date', 'Description', 'Amount ($)'],
        money: [2],
        rows: byPdf.flat().map(t => [t.Date, t.Description, t.Amount]),
      },
    };
  },
};
