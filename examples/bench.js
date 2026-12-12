// node examples/bench.js   (npm run bench)
// Times every function on a generated 1500-paragraph docx, median of 5, and exits non-zero if any median is over its budget.
// Not in CI: timings are noisy on shared runners. Run it on your own machine before publishing (npm run release-check does).
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import * as bo from '../src/index.js';
import { miniDocx } from '../test/helpers.js';

const PARAGRAPHS = 1500;
const RUNS = 5;
const A = { actor: 'agent:bench' };
/** Budget in ms per step: about 3x the typical median measured on the author's machine (8 runs, 2026-12-12; the commit message lists them).
 * checkCite is about 0.1 ms, so its budget is a 2 ms floor rather than 3x. */
const BUDGET_MS = { 'first open': 200, 'open again': 175, find: 25, edit: 180, cite: 165, checkCite: 2, verify: 185, history: 8 };

const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'bareoffice-bench-'));
process.env.BAREOFFICE_HOME = path.join(tmp, 'home');
const body = Array.from({ length: PARAGRAPHS }, (_, i) => `<w:p><w:r><w:t>Paragraph ${i + 1} has its own words alpha${i + 1} beta${i + 1} gamma${i + 1}.</w:t></w:r></w:p>`).join('');
const median = (xs) => [...xs].sort((a, b) => a - b)[Math.floor(xs.length / 2)];
const time = (fn) => { const t = performance.now(); fn(); return performance.now() - t; };

/** Run `fn(run)` RUNS times, each on its own fresh copy of the document; return the median ms. `prep` is not timed. */
function measure(prep, fn) {
  const ms = [];
  for (let r = 0; r < RUNS; r += 1) {
    const file = path.join(tmp, `doc-${Math.random().toString(36).slice(2)}.docx`);
    fs.writeFileSync(file, miniDocx(body));
    const ctx = prep(fs.realpathSync(file));
    ms.push(time(() => fn(ctx)));
  }
  return median(ms);
}
const opened = (file) => ({ file, doc: bo.open(file, A) });
const mid = `Paragraph ${PARAGRAPHS / 2} has its own words`;

const results = {
  'first open': measure((file) => ({ file }), ({ file }) => bo.open(file, A)),
  'open again': measure((file) => { bo.open(file, A); return { file }; }, ({ file }) => bo.open(file, A)),
  find: measure(opened, ({ doc }) => bo.find(doc, mid)),
  edit: measure(opened, ({ doc }) => bo.edit(doc, { op: 'replace', chunk: doc.ids[PARAGRAPHS / 2].id, text: 'Changed by the bench.' }, A)),
  cite: measure(opened, ({ doc }) => bo.cite(doc, doc.ids[PARAGRAPHS / 2].id, 'has its own words', A)),
  checkCite: (() => {
    const file = path.join(tmp, 'cc.docx'); fs.writeFileSync(file, miniDocx(body));
    const doc = bo.open(fs.realpathSync(file), A);
    const c = bo.cite(doc, doc.ids[PARAGRAPHS / 2].id, 'has its own words', A);
    return median(Array.from({ length: RUNS }, () => time(() => { if (!bo.checkCite(c)) throw new Error('checkCite failed'); })));
  })(),
  verify: measure((file) => { bo.open(file, A); return { file }; }, ({ file }) => { if (!bo.verify(file).ok) throw new Error('verify failed'); }),
  history: measure((file) => { bo.open(file, A); return { file }; }, ({ file }) => bo.history(file)),
};

let over = 0;
console.log(`${PARAGRAPHS} paragraphs, median of ${RUNS}\n`);
console.log('step'.padEnd(12), 'median ms'.padStart(10), 'budget ms'.padStart(10), '');
for (const [name, ms] of Object.entries(results)) {
  const budget = BUDGET_MS[name];
  const bad = ms > budget;
  if (bad) over += 1;
  console.log(name.padEnd(12), ms.toFixed(1).padStart(10), String(budget).padStart(10), bad ? ' OVER BUDGET' : ' ok');
}
fs.rmSync(tmp, { recursive: true, force: true });
console.log(`\n${over ? `✗ ${over} step(s) over budget` : '✓ every step is within its budget'}`);
process.exit(over ? 1 : 0);
