// Page wiring: one tab per bank; each tab has one or more file pickers, and
// each picker has one or more "process" buttons that produce an Excel file.

import { readPdf } from './pdf-text.js';
import { TOOLS } from './banks/index.js';
import { BANKS } from './config.js';
import { fmtMoney } from './banks/common.js';

const HOLDER_KEY = 'everbank-holder-names';

const el = (tag, attrs = {}, ...kids) => {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (k === 'class') e.className = v;
    else if (k === 'text') e.textContent = v;
    else e.setAttribute(k, v);
  }
  for (const k of kids) if (k) e.append(k);
  return e;
};

function sizeText(n) {
  return n < 1024 * 1024 ? `${Math.max(1, Math.round(n / 1024))} KB` : `${(n / 1024 / 1024).toFixed(1)} MB`;
}

function holderNames() {
  return (localStorage.getItem(HOLDER_KEY) || '').split(/[;\n]/).map(s => s.trim()).filter(Boolean);
}

// ── One picker ("group") with its buttons, log and results ─────────────────
function buildGroup(bank, group) {
  const box = el('div', { class: 'step' });
  box.append(el('h2', { text: group.heading }));
  if (group.note) box.append(el('p', { class: 'note-inline', text: group.note }));

  if (group.holderSetting) {
    const input = el('input', { type: 'text', class: 'text-input', placeholder: 'e.g. Jane Q Public; JANE Q PUBLIC', value: holderNames().join('; ') });
    input.addEventListener('change', () => localStorage.setItem(HOLDER_KEY, input.value));
    box.append(el('label', { class: 'setting' },
      el('span', { text: 'Account holder name(s) as printed on the statement' }),
      input,
      el('small', { text: 'Lines starting with these names are not treated as transaction details. Separate names with ";". Saved in this browser only.' })));
  }

  const input = el('input', { type: 'file', accept: 'application/pdf,.pdf', multiple: '' });
  const drop = el('label', { class: 'drop' }, input,
    el('span', { class: 'drop-text', text: 'Drop PDF statements here, or click to browse' }));
  const list = el('ul', { class: 'file-list' });
  const buttons = el('div', { class: 'row buttons' });
  const status = el('p', { class: 'note' });
  const results = el('div', { class: 'results' });
  box.append(drop, list, buttons, status, results);

  let files = [];
  const setFiles = (fs) => {
    files = [...fs].filter(f => /\.pdf$/i.test(f.name)).sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
    list.replaceChildren(...files.map(f => el('li', {}, el('span', { text: f.name }), el('span', { class: 'size', text: sizeText(f.size) }))));
    for (const b of buttons.querySelectorAll('button')) b.disabled = !files.length;
    status.textContent = files.length ? `${files.length} PDF${files.length > 1 ? 's' : ''} selected (processed in name order).` : '';
    results.replaceChildren();
  };
  input.addEventListener('change', () => setFiles(input.files));
  drop.addEventListener('dragover', e => { e.preventDefault(); drop.classList.add('over'); });
  drop.addEventListener('dragleave', () => drop.classList.remove('over'));
  drop.addEventListener('drop', e => { e.preventDefault(); drop.classList.remove('over'); setFiles(e.dataTransfer.files); });

  for (const toolId of group.tools) {
    const tool = TOOLS[toolId];
    const btn = el('button', { class: 'primary', text: group.tools.length > 1 ? `Process ${tool.title.toLowerCase()}` : 'Process statements' });
    btn.disabled = true;
    btn.addEventListener('click', () => run(tool, files, results, status, buttons));
    buttons.append(btn);
  }
  return box;
}

async function run(tool, files, results, status, buttons) {
  const btns = [...buttons.querySelectorAll('button')];
  btns.forEach(b => { b.disabled = true; });
  const logLines = [];
  const log = (text, kind = '') => logLines.push({ text, kind });
  try {
    const docs = [];
    for (let i = 0; i < files.length; i++) {
      status.textContent = `Reading ${files[i].name} (${i + 1} of ${files.length})…`;
      try {
        docs.push({ name: files[i].name, pages: await readPdf(await files[i].arrayBuffer(), { dedupe: tool.dedupe }) });
      } catch (err) {
        log(`${files[i].name}: ERROR - could not read PDF (${err.message || err}) (skipped)`, 'err');
      }
    }
    status.textContent = 'Building workbook…';
    const res = tool.process(docs, log, { holderNames: holderNames() });
    const blob = new Blob([res.workbook.toBytes()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    showResult(tool, res, blob, logLines, results);
    const warnings = logLines.filter(l => l.kind === 'warn' || l.kind === 'err').length;
    status.textContent = warnings ? `Done, with ${warnings} warning${warnings > 1 ? 's' : ''} – see below.` : 'Done.';
  } catch (err) {
    console.error(err);
    status.textContent = `Something went wrong: ${err.message || err}`;
  } finally {
    btns.forEach(b => { b.disabled = !files.length; });
  }
}

function showResult(tool, res, blob, logLines, results) {
  const url = URL.createObjectURL(blob);
  const card = el('div', { class: 'result' });
  const a = el('a', { href: url, download: tool.outputName, class: 'download', text: `Download ${tool.outputName}` });
  card.append(el('h3', { text: tool.title }), a);

  const pre = el('pre', { class: 'log' });
  for (const l of logLines) pre.append(el('span', { class: l.kind, text: l.text + '\n' }));
  card.append(pre);

  const { headers, rows, money = [], sumCols = [] } = res.preview;
  const fmt = (v, j) => (v === null || v === undefined || v === '' ? '' : money.includes(j) ? fmtMoney(v) : String(v));
  const table = el('table', { class: 'preview' });
  table.append(el('thead', {}, el('tr', {}, ...headers.map((h, j) => el('th', { class: money.includes(j) ? 'num' : '', text: h })))));
  const tbody = el('tbody');
  for (const r of rows) tbody.append(el('tr', {}, ...r.map((v, j) => el('td', { class: money.includes(j) ? 'num' : '', text: fmt(v, j) }))));
  table.append(tbody);
  if (sumCols.length) {
    const sums = headers.map((_, j) => (sumCols.includes(j) ? rows.reduce((s, r) => s + (r[j] || 0), 0) : null));
    table.append(el('tfoot', {}, el('tr', {}, ...headers.map((_, j) =>
      el('td', { class: money.includes(j) ? 'num' : '', text: j === 0 ? 'Total' : sums[j] === null ? '' : fmtMoney(sums[j]) })))));
  }
  card.append(el('div', { class: 'table-wrap' }, table));
  card.dataset.tool = tool.id;
  const old = results.querySelector(`[data-tool="${tool.id}"]`);
  if (old) {
    URL.revokeObjectURL(old.querySelector('a.download').href);
    old.replaceWith(card);
  } else results.append(card);
}

// ── Tabs ────────────────────────────────────────────────────────────────────
const nav = document.getElementById('tabs');
const main = document.getElementById('panels');
const tabs = [];

for (const bank of BANKS) {
  const tab = el('button', { class: 'tab', role: 'tab', text: bank.name });
  tab.dataset.panel = bank.id;
  nav.append(tab);
  tabs.push(tab);

  const panel = el('section', { id: 'panel-' + bank.id, class: 'panel', role: 'tabpanel' });
  panel.append(el('p', { class: 'lead', text: bank.lead }));
  for (const g of bank.groups) panel.append(buildGroup(bank, g));
  main.append(panel);
}

function show(id) {
  for (const t of tabs) {
    const on = t.dataset.panel === id;
    t.classList.toggle('active', on);
    t.setAttribute('aria-selected', on);
    document.getElementById('panel-' + t.dataset.panel).hidden = !on;
  }
}
for (const t of tabs) {
  t.addEventListener('click', () => { show(t.dataset.panel); history.replaceState(null, '', '#' + t.dataset.panel); });
}
const fromHash = location.hash.slice(1);
show(BANKS.some(b => b.id === fromHash) ? fromHash : BANKS[0].id);
