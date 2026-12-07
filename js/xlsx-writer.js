// Minimal .xlsx writer: one or more sheets with styled cells, column widths,
// row heights, frozen panes, an auto-filter and formulas. Enough to produce
// the same workbooks the Python/openpyxl scripts made.
//
//   const wb = new Workbook();
//   const ws = wb.addSheet('Account Activity');
//   ws.width('A', 12); ws.height(1, 20);
//   ws.set(1, 1, 'Date', { font: { bold: true, color: 'FFFFFF' }, fill: '003087', border: true });
//   ws.set(2, 1, xlDate(2026, 1, 5), { numFmt: 'yyyy-mm-dd' });
//   ws.set(3, 2, { formula: 'SUM(B2:B2)' });
//   ws.freeze = 'A2'; ws.autoFilter = 'A1:F9';
//   const bytes = wb.toBytes();   // Uint8Array
//
// Style: { font: {name, size, bold, color}, fill: 'RRGGBB', border: true
//          (thin, light gray all round), align: {h, v, wrap}, numFmt: '...' }

import { zipSync, strToU8 } from '../vendor/fflate.js';

const BORDER_COLOR = 'CCCCCC';

export function xlDate(y, m, d) {
  return { date: [y, m, d] };
}

function serial([y, m, d]) {
  return (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000;
}

function esc(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function colLetter(n) {
  let s = '';
  while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = (n - 1 - r) / 26; }
  return s;
}

class Sheet {
  constructor(name, styles) {
    this.name = name;
    this.styles = styles;
    this.rows = new Map();     // row -> Map(col -> {value, s})
    this.widths = new Map();   // letter -> width
    this.heights = new Map();  // row -> height
    this.freeze = null;
    this.autoFilter = null;
  }
  width(letter, w) { this.widths.set(letter, w); }
  height(row, h) { this.heights.set(row, h); }
  set(row, col, value, style = null) {
    if (!this.rows.has(row)) this.rows.set(row, new Map());
    this.rows.get(row).set(col, { value, s: this.styles.xf(style) });
  }

  xml() {
    const out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'];
    out.push('<sheetViews><sheetView workbookViewId="0">');
    if (this.freeze) {
      const m = /^([A-Z]+)(\d+)$/.exec(this.freeze);
      const ySplit = Number(m[2]) - 1;
      out.push(`<pane ySplit="${ySplit}" topLeftCell="${this.freeze}" activePane="bottomLeft" state="frozen"/>` +
        `<selection pane="bottomLeft" activeCell="${this.freeze}" sqref="${this.freeze}"/>`);
    }
    out.push('</sheetView></sheetViews>');
    out.push('<sheetFormatPr defaultRowHeight="15"/>');
    if (this.widths.size) {
      out.push('<cols>');
      const cols = [...this.widths].map(([l, w]) => [l.split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0), w])
        .sort((a, b) => a[0] - b[0]);
      for (const [n, w] of cols) out.push(`<col min="${n}" max="${n}" width="${w}" customWidth="1"/>`);
      out.push('</cols>');
    }
    out.push('<sheetData>');
    const rowNums = new Set([...this.rows.keys(), ...this.heights.keys()]);
    for (const r of [...rowNums].sort((a, b) => a - b)) {
      const h = this.heights.get(r);
      out.push(`<row r="${r}"${h ? ` ht="${h}" customHeight="1"` : ''}>`);
      const cells = this.rows.get(r) || new Map();
      for (const c of [...cells.keys()].sort((a, b) => a - b)) {
        const { value, s } = cells.get(c);
        const ref = colLetter(c) + r;
        const sa = s ? ` s="${s}"` : '';
        if (value === null || value === undefined || value === '') out.push(`<c r="${ref}"${sa}/>`);
        else if (typeof value === 'number') out.push(`<c r="${ref}"${sa}><v>${value}</v></c>`);
        else if (typeof value === 'string') out.push(`<c r="${ref}"${sa} t="inlineStr"><is><t xml:space="preserve">${esc(value)}</t></is></c>`);
        else if (value.date) out.push(`<c r="${ref}"${sa}><v>${serial(value.date)}</v></c>`);
        else if (value.formula) out.push(`<c r="${ref}"${sa}><f>${esc(value.formula)}</f></c>`);
        else throw new Error('Unsupported cell value');
      }
      out.push('</row>');
    }
    out.push('</sheetData>');
    if (this.autoFilter) out.push(`<autoFilter ref="${this.autoFilter}"/>`);
    out.push('<pageMargins left="0.75" right="0.75" top="1" bottom="1" header="0.5" footer="0.5"/>');
    out.push('</worksheet>');
    return out.join('');
  }
}

class Styles {
  constructor() {
    this.fonts = ['<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>'];
    this.fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
    this.borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
    this.numFmts = [];        // [id, code]
    this.xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
    this.xfIndex = new Map();
  }
  static add(list, xml) {
    let i = list.indexOf(xml);
    if (i < 0) { list.push(xml); i = list.length - 1; }
    return i;
  }
  xf(style) {
    if (!style) return 0;
    const key = JSON.stringify(style);
    if (this.xfIndex.has(key)) return this.xfIndex.get(key);

    let fontId = 0;
    if (style.font) {
      const f = { name: 'Arial', size: 10, bold: false, color: '000000', ...style.font };
      fontId = Styles.add(this.fonts,
        `<font>${f.bold ? '<b/>' : ''}<sz val="${f.size}"/><color rgb="FF${f.color}"/><name val="${esc(f.name)}"/><family val="2"/></font>`);
    }
    const fillId = style.fill
      ? Styles.add(this.fills, `<fill><patternFill patternType="solid"><fgColor rgb="FF${style.fill}"/><bgColor indexed="64"/></patternFill></fill>`)
      : 0;
    const side = n => `<${n} style="thin"><color rgb="FF${BORDER_COLOR}"/></${n}>`;
    const borderId = style.border
      ? Styles.add(this.borders, `<border>${side('left')}${side('right')}${side('top')}${side('bottom')}<diagonal/></border>`)
      : 0;
    let numFmtId = 0;
    if (style.numFmt) {
      let e = this.numFmts.find(([, code]) => code === style.numFmt);
      if (!e) { e = [164 + this.numFmts.length, style.numFmt]; this.numFmts.push(e); }
      numFmtId = e[0];
    }
    let align = '';
    if (style.align) {
      const a = style.align;
      align = `<alignment${a.h ? ` horizontal="${a.h}"` : ''}${a.v ? ` vertical="${a.v}"` : ''}${a.wrap ? ' wrapText="1"' : ''}/>`;
    }
    const xml = `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"` +
      `${numFmtId ? ' applyNumberFormat="1"' : ''}${fontId ? ' applyFont="1"' : ''}${fillId ? ' applyFill="1"' : ''}` +
      `${borderId ? ' applyBorder="1"' : ''}${align ? ' applyAlignment="1">' + align + '</xf>' : '/>'}`;
    const id = Styles.add(this.xfs, xml);
    this.xfIndex.set(key, id);
    return id;
  }
  xml() {
    const nf = this.numFmts.length
      ? `<numFmts count="${this.numFmts.length}">${this.numFmts.map(([id, c]) => `<numFmt numFmtId="${id}" formatCode="${esc(c)}"/>`).join('')}</numFmts>`
      : '';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' + nf +
      `<fonts count="${this.fonts.length}">${this.fonts.join('')}</fonts>` +
      `<fills count="${this.fills.length}">${this.fills.join('')}</fills>` +
      `<borders count="${this.borders.length}">${this.borders.join('')}</borders>` +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      `<cellXfs count="${this.xfs.length}">${this.xfs.join('')}</cellXfs>` +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '</styleSheet>';
  }
}

export class Workbook {
  constructor() {
    this.styles = new Styles();
    this.sheets = [];
  }
  addSheet(name) {
    const ws = new Sheet(name, this.styles);
    this.sheets.push(ws);
    return ws;
  }
  toBytes() {
    const files = {};
    const sheetEntries = this.sheets.map((_, i) => i + 1);
    files['[Content_Types].xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      sheetEntries.map(i => `<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '</Types>';
    files['_rels/.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>';
    files['xl/workbook.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<bookViews><workbookView/></bookViews><sheets>' +
      this.sheets.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') +
      '</sheets>' +
      // Formulas are stored without cached results, so have Excel calculate on open.
      '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>';
    files['xl/_rels/workbook.xml.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      sheetEntries.map(i => `<Relationship Id="rId${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i}.xml"/>`).join('') +
      `<Relationship Id="rId${this.sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
      '</Relationships>';
    this.sheets.forEach((s, i) => { files[`xl/worksheets/sheet${i + 1}.xml`] = s.xml(); });
    files['xl/styles.xml'] = this.styles.xml();   // after the sheets, which register styles
    const enc = {};
    for (const [k, v] of Object.entries(files)) enc[k] = strToU8(v);
    return zipSync(enc, { level: 6 });
  }
}

// Shared look used by every bank's workbook (same as the Python scripts).
export const C = {
  DARK_BLUE: '003087', LIGHT_GRAY: 'F5F5F5', WHITE: 'FFFFFF',
  GREEN_TXT: '1A6E1A', RED_TXT: 'C00000',
};
export const font = (o = {}) => ({ name: 'Arial', size: 10, bold: false, color: '000000', ...o });
export const CENTER = { h: 'center', v: 'center' };
export const CENTER_WRAP = { h: 'center', v: 'center', wrap: true };
export const LEFT = { h: 'left', v: 'center' };
export const RIGHT = { h: 'right', v: 'center' };
