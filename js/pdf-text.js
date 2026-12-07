// Text extraction built on pdf.js, shaped like pdfplumber's output so the
// parsing rules from the Python scripts can be ported unchanged.
//
//   readPdf(bytes, {dedupe}) -> [{text, lines, words}] one entry per page
//     words: [{text, x0, x1, top, bottom}]   (like page.extract_words())
//     text:  "line\nline\n..."                (like page.extract_text())
//     lines: text split on newlines, each line trimmed
//
// Coordinates follow pdfplumber: points, x from the left, `top` measured
// down from the top of the page. {dedupe: true} drops overprinted duplicate
// characters first, like pdfplumber's page.dedupe_chars().

import * as pdfjsLib from '../vendor/pdfjs/pdf.min.mjs';

if (typeof window !== 'undefined') {
  pdfjsLib.GlobalWorkerOptions.workerSrc =
    new URL('../vendor/pdfjs/pdf.worker.min.mjs', import.meta.url).href;
}

export { pdfjsLib };

const X_TOLERANCE = 3;      // pdfplumber default
const Y_TOLERANCE = 3;      // pdfplumber default
const DEDUPE_TOLERANCE = 1; // pdfplumber dedupe_chars default

// Split each pdf.js text run into single characters with estimated positions.
function runsToChars(items, pageHeight) {
  const chars = [];
  for (const it of items) {
    const str = it.str;
    if (!str) continue;
    const [a, b, , , e, f] = it.transform;
    if (Math.abs(b) > Math.abs(a)) continue;           // skip rotated/vertical text
    const size = it.height || Math.hypot(a, b) || 10;
    const cw = str.length ? (it.width || 0) / str.length : 0;
    const top = pageHeight - f - size * 0.8;           // approx. ascent
    const bottom = top + size;
    for (let i = 0; i < str.length; i++) {
      const x0 = e + i * cw;
      chars.push({ text: str[i], x0, x1: x0 + cw, top, bottom, font: it.fontName, size });
    }
  }
  return chars;
}

// Like pdfplumber's dedupe_chars(): a character that repeats an earlier one
// (same text, font and size, within 1pt) is dropped.
function dedupeChars(chars) {
  const kept = [];
  const seen = new Map();   // text -> kept chars with that text
  for (const c of chars) {
    if (/\s/.test(c.text)) { kept.push(c); continue; }
    const list = seen.get(c.text) || [];
    const dup = list.some(k => k.font === c.font && Math.abs(k.size - c.size) < 0.01
      && Math.abs(k.x0 - c.x0) <= DEDUPE_TOLERANCE && Math.abs(k.top - c.top) <= DEDUPE_TOLERANCE);
    if (dup) continue;
    list.push(c);
    seen.set(c.text, list);
    kept.push(c);
  }
  return kept;
}

// Group objects whose `top` values are within tolerance of each other.
function clusterByTop(objs, tol) {
  const sorted = [...objs].sort((p, q) => p.top - q.top);
  const groups = [];
  let last = null;
  for (const o of sorted) {
    if (last !== null && o.top - last <= tol) groups[groups.length - 1].push(o);
    else groups.push([o]);
    last = o.top;
  }
  return groups;
}

function charsToWords(chars) {
  const words = [];
  for (const line of clusterByTop(chars, Y_TOLERANCE)) {
    line.sort((p, q) => p.x0 - q.x0);
    let cur = null;
    const flush = () => { if (cur) words.push(cur); cur = null; };
    for (const c of line) {
      if (/\s/.test(c.text)) { flush(); continue; }
      if (cur && c.x0 > cur.x1 + X_TOLERANCE) flush();
      if (!cur) cur = { text: c.text, x0: c.x0, x1: c.x1, top: c.top, bottom: c.bottom };
      else {
        cur.text += c.text;
        cur.x1 = Math.max(cur.x1, c.x1);
        cur.top = Math.min(cur.top, c.top);
        cur.bottom = Math.max(cur.bottom, c.bottom);
      }
    }
    flush();
  }
  return words;
}

function wordsToText(words) {
  return clusterByTop(words, Y_TOLERANCE)
    .map(line => line.sort((p, q) => p.x0 - q.x0).map(w => w.text).join(' '))
    .join('\n');
}

export async function readPdf(bytes, { dedupe = false } = {}) {
  // pdf.js takes ownership of the buffer it is given, so pass a copy.
  const data = new Uint8Array(bytes).slice(0);
  const task = pdfjsLib.getDocument({ data, isEvalSupported: false });
  const pdf = await task.promise;
  const pages = [];
  try {
    for (let n = 1; n <= pdf.numPages; n++) {
      const page = await pdf.getPage(n);
      const viewport = page.getViewport({ scale: 1 });
      const content = await page.getTextContent();
      let chars = runsToChars(content.items, viewport.height);
      if (dedupe) chars = dedupeChars(chars);
      const words = charsToWords(chars);
      const text = wordsToText(words);
      pages.push({ text, words, lines: text.split('\n').map(s => s.trim()) });
      page.cleanup();
    }
  } finally {
    await task.destroy();
  }
  return pages;
}
