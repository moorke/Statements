// Runs one of the page's processors from the command line, for testing:
//   node tests/run-node.mjs <tool-id> <folder-with-pdfs> <output.xlsx> [holder name ...]
// tool-id: axos | chase | everbank-checking | everbank-interest | m1-transactions | m1-interest

import { readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL, fileURLToPath } from 'node:url';
import { pdfjsLib, readPdf } from '../js/pdf-text.js';
import { TOOLS } from '../js/banks/index.js';

pdfjsLib.GlobalWorkerOptions.workerSrc =
  pathToFileURL(fileURLToPath(new URL('../vendor/pdfjs/pdf.worker.min.mjs', import.meta.url))).href;

const [id, dir, out, ...names] = process.argv.slice(2);
const tool = TOOLS[id];
if (!tool) { console.error(`Unknown tool ${id}. Choose: ${Object.keys(TOOLS).join(', ')}`); process.exit(1); }

const files = readdirSync(dir).filter(f => f.toLowerCase().endsWith('.pdf')).sort();
const docs = [];
for (const f of files) docs.push({ name: f, pages: await readPdf(readFileSync(join(dir, f)), { dedupe: tool.dedupe }) });

const result = tool.process(docs, (msg) => console.log(msg), { holderNames: names });
writeFileSync(out, result.workbook.toBytes());
console.log(`Saved: ${out}`);
