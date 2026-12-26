// node examples/walk.js [--no-bench]   (npm run walk)
// One walk through all eight functions on a COPY of test/fixtures/fixture.docx, with a throwaway store
// (a temp BAREOFFICE_HOME, never your real ~/.bareoffice). Every step prints what it did, what it expected,
// what it got, ✓ or ✗, and the milliseconds it took. Then a speed section times each function on a
// 1500-paragraph document against a budget. Exits 1 if anything fails. --no-bench skips the speed section
// (npm test uses that: timings are noisy on shared CI runners).
import { createHash } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import * as bo from '../src/index.js';
import { readZip, entryData, replaceEntry } from '../src/zip.js';
import { ledgerPath } from '../src/store.js';
import { DOC_XML, paragraphs, replaceText } from '../src/docx.js';
import { miniDocx } from '../test/helpers.js';

const root = path.resolve(import.meta.dirname, '..');
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'bareoffice-walk-'));
const home = path.join(tmp, 'home');
process.env.BAREOFFICE_HOME = home;
const doc = path.join(tmp, 'fixture.docx');
fs.copyFileSync(path.join(root, 'test/fixtures/fixture.docx'), doc);
const file = fs.realpathSync(doc);
const ledger = ledgerPath(file);
const A = { actor: 'agent:walk' };
const read = () => fs.readFileSync(ledger, 'utf8');
const ledgerLines = () => read().trim().split('\n');
const rowsOf = () => ledgerLines().map((l) => JSON.parse(l));
const writeRows = (rows) => fs.writeFileSync(ledger, `${rows.map((l) => JSON.stringify(l)).join('\n')}\n`);
const docXml = () => entryData(readZip(fs.readFileSync(file)).entries.find((e) => e.name === DOC_XML)).toString('utf8');
const sha = (s) => `sha256:${createHash('sha256').update(s).digest('hex')}`;
const NEW_TEXT = 'Paragraph number 3 now says: payment is due within 14 days.';

let total = 0;
const failed = [];
function must(cond, msg) { if (!cond) throw new Error(msg); }
/** Run one step. `fn` returns a string describing what it got, or throws (via must) when it did not behave. */
function step(did, expected, fn) {
  total += 1;
  const t = performance.now();
  let got; let ok = true;
  try { got = fn(); } catch (e) { ok = false; got = `${/** @type {Error} */ (e).message}`; }
  const ms = performance.now() - t;
  if (!ok) failed.push(`${total}. ${did}`);
  console.log(`\n${total}. ${did}\n   expected: ${expected}\n   got:      ${got}\n   ${ok ? '✓' : '✗'} ${ms.toFixed(1)} ms`);
}
/** Write a damaged ledger, run `fn`, always put the good ledger back, and check verify passes again. */
function damaged(make, fn) {
  const good = read();
  try { make(); return fn(); } finally { fs.writeFileSync(ledger, good); must(bo.verify(file).ok, 'restoring the ledger did not make verify pass'); }
}
const problemsOf = () => bo.verify(file).problems;

console.log(`bareoffice walk: a copy of the test fixture and a throwaway store in ${tmp}\nYour real ~/.bareoffice and your documents are never touched.`);

/** @type {import('../src/index.js').Doc} */ let d;
let hit; let cited;
step('Open the document. Every paragraph gets an ID and the ledger starts.', 'a ledger file exists; every paragraph has an ID', () => {
  d = bo.open(file, A);
  must(fs.existsSync(ledger), 'no ledger file');
  must(d.ids.length > 0, 'no paragraph IDs');
  return `${d.ids.length} paragraphs have IDs; ledger has ${ledgerLines().length} line(s)`;
});

step('Read paragraphs 2 to 4.', 'their IDs, addresses and text; no ledger line', () => {
  const before = read();
  const part = bo.read(d, 2, 4);
  must(part.map((x) => x.addr).join() === 'p:2,p:3,p:4' && part.every((x, k) => x.chunk === d.ids[k + 1].id), 'not paragraphs 2 to 4');
  must(part[2].text.startsWith('Paragraph number 3 '), `p:4 reads ${JSON.stringify(part[2].text)}`);
  must(read() === before, 'the ledger changed');
  return `${part.length} paragraphs, ${part[0].addr} to ${part.at(-1).addr}; ledger unchanged`;
});

step('Edit one paragraph (paragraph 3).', 'a "replace" line signed by agent:walk', () => {
  [hit] = bo.find(d, 'Paragraph number 3 ');
  bo.edit(d, { op: 'replace', chunk: hit.chunk, text: NEW_TEXT }, A);
  const s = JSON.parse(ledgerLines().at(-1)).signed;
  must(s.op === 'replace' && s.actor === A.actor, `last line is op=${s.op} actor=${s.actor}`);
  return `line ${s.seq}: who=${s.actor} op=${s.op} paragraph=${s.changes[0].addr}`;
});

step('Verify: is the ledger intact and does it match the document?', 'ok', () => {
  const v = bo.verify(file);
  must(v.ok, `problems: ${v.problems.join('; ')}`);
  return 'the ledger is intact and matches the document';
});

step('Tamper: change one word of stored text (14 days -> 90 days), then verify.', 'verify fails: "text does not match its hash"', () => damaged(
  () => fs.writeFileSync(ledger, read().replace('within 14 days', 'within 90 days')),
  () => {
    const p = problemsOf();
    must(p.some((x) => /text does not match its hash/.test(x)), `got: ${p.join('; ') || 'no problems (verify passed)'}`);
    return `${p.join('; ')} (ledger restored, verify ✓ again)`;
  }));

step('Tamper: change the actor on line 1 (agent:walk -> agent:evil), then verify.', 'verify fails: "bad signature" and "chain broken"', () => damaged(
  () => fs.writeFileSync(ledger, read().replace('"actor":"agent:walk"', '"actor":"agent:evil"')),
  () => {
    const p = problemsOf().join('; ');
    must(/bad signature/.test(p) && /chain broken/.test(p), `got: ${p || 'no problems (verify passed)'}`);
    return `${p} (ledger restored)`;
  }));

step('Change the document behind bareoffice\'s back (rewrite paragraph 7 inside the .docx), verify, then open again.', 'verify fails; opening logs an "outside" line with actor "unknown"; verify passes', () => {
  const xml = docXml();
  const p = paragraphs(xml).find((q) => q.text.startsWith('Paragraph number 7 '));
  const sneaky = `${p.text} (changed by someone else)`;
  fs.writeFileSync(file, replaceEntry(readZip(fs.readFileSync(file)), DOC_XML, Buffer.from(replaceText(xml, p, sneaky))));
  must(!bo.verify(file).ok, 'verify did not notice the changed document');
  d = bo.open(file, A);
  const o = bo.history(file).find((e) => e.op === 'outside');
  must(!!o && o.actor === 'unknown' && o.changes[0].after_text === sneaky, 'no "outside" line from "unknown" with the new text');
  must(bo.verify(file).ok, 'verify still fails after the change was logged');
  return `verify failed, then logged op=${o.op} actor=${o.actor} paragraph=${o.changes[0].addr}; verify ✓ now`;
});

step('Find a phrase ("number 7 has"), and one that is not there.', 'one hit; the missing phrase finds nothing', () => {
  const hits = bo.find(d, 'number 7 has');
  must(hits.length === 1, `${hits.length} hits`);
  must(bo.find(d, 'zzz not in this document zzz').length === 0, 'a missing phrase was found');
  hit = hits[0];
  return `1 hit at ${hit.addr} (${hit.chunk}); the missing phrase found nothing`;
});

step('Cite the quote word for word. This logs a line and returns a proof.', 'a "cite" line whose quote hash is signed', () => {
  cited = bo.cite(d, hit.chunk, 'number 7 has', A);
  const s = JSON.parse(ledgerLines().at(-1)).signed;
  must(s.op === 'cite' && String(s.quote_hash).startsWith('sha256:'), `last line is op=${s.op}`);
  must(bo.verify(file).ok, 'verify fails after cite');
  fs.writeFileSync(path.join(tmp, 'cite.json'), JSON.stringify(cited));
  return `line ${s.seq}: op=cite, quote "${cited.quote}"`;
});

step('Check the citation offline: true, altered quote, swapped paragraph text, and from the saved JSON in a fresh process.', 'true; false; false; true', () => {
  must(bo.checkCite(cited) === true, 'checkCite is not true for the real citation');
  must(bo.checkCite({ ...cited, quote: 'number 8 has' }) === false, 'checkCite is not false for an altered quote');
  must(bo.checkCite({ ...cited, text: `Another paragraph that contains ${cited.quote}` }) === false, 'checkCite is not false for swapped paragraph text');
  const code = "import fs from 'node:fs'; import * as bo from './src/index.js'; console.log(bo.checkCite(JSON.parse(fs.readFileSync(process.argv[1], 'utf8'))));";
  const fresh = execFileSync(process.execPath, ['--input-type=module', '-e', code, path.join(tmp, 'cite.json')], { cwd: root, env: { ...process.env, BAREOFFICE_HOME: path.join(tmp, 'empty-home') } }).toString().trim();
  must(fresh === 'true', `the fresh process said ${fresh}`);
  return 'true, false, false, and true from the saved file in a fresh process (no document, no ledger)';
});

step('Cite words that are not in that paragraph.', 'refused ("not in that chunk"); the ledger is unchanged', () => {
  const before = read();
  let msg = '';
  try { bo.cite(d, hit.chunk, 'words the paragraph does not contain', A); } catch (e) { msg = /** @type {Error} */ (e).message; }
  must(/not in that chunk/.test(msg), `got: ${msg || 'no error'}`);
  must(read() === before, 'the ledger changed');
  return `refused: "${msg}"; ledger unchanged`;
});

step('Tamper: break the JSON on line 2 (delete a colon), then verify.', 'verify fails: "line 2: not valid JSON" and "line 3: prev hash does not match the line before (chain broken)"', () => damaged(
  () => { const l = ledgerLines(); l[1] = l[1].replace(':', ''); fs.writeFileSync(ledger, `${l.join('\n')}\n`); },
  () => {
    const p = problemsOf().join('; ');
    must(/line 2: not valid JSON/.test(p) && /line 3: prev hash does not match the line before \(chain broken\)/.test(p), `got: ${p || 'no problems (verify passed)'}`);
    return `${p} (ledger restored)`;
  }));

step('Tamper: change the quoted words in the ledger (number 7 -> number 8), then verify.', 'verify fails: "text does not match its hash"', () => damaged(
  () => { must(read().includes(':"number 7 has"'), 'quote not found in ledger'); fs.writeFileSync(ledger, read().replace(':"number 7 has"', ':"number 8 has"')); },
  () => {
    const p = problemsOf().join('; ');
    must(/text does not match its hash/.test(p), `got: ${p || 'no problems (verify passed)'}`);
    return `${p} (ledger restored)`;
  }));

step('Swap the stored quote for other words under a hash that fits them (the signed quote hash no longer matches).', 'verify fails: "swapped quote"', () => damaged(
  () => {
    const rows = rowsOf(); const last = rows.at(-1);
    delete last.text[last.signed.quote_hash];
    last.text[sha('forged words')] = 'forged words';
    writeRows(rows);
  },
  () => {
    const p = problemsOf();
    must(p.some((x) => /swapped quote/.test(x)), `got: ${p.join('; ') || 'no problems (verify passed)'}`);
    return `${p.join('; ')} (ledger restored)`;
  }));

step('Redact: blank the stored words of the edit (the ledger keeps their hash), then verify and read history.', 'verify still ✓ and lists the redaction; history shows null for the words', () => {
  let after; let listed;
  damaged(
    () => {
      const rows = rowsOf();
      const key = Object.keys(rows[1].text).find((k) => rows[1].text[k] === NEW_TEXT);
      must(!!key, 'edit text not found in ledger');
      rows[1].text[key] = '';
      writeRows(rows);
    },
    () => {
      const v = bo.verify(file);
      must(v.ok && v.redacted?.length === 1, `ok=${v.ok}, redacted=${v.redacted?.length}, problems: ${v.problems.join('; ')}`);
      listed = v.redacted[0].line;
      after = bo.history(file).find((e) => e.op === 'replace').changes[0].after_text;
      return '';
    });
  must(after === null, `redacted after_text is ${JSON.stringify(after)}, not null`);
  const restored = bo.history(file).find((e) => e.op === 'replace').changes[0].after_text;
  must(restored === NEW_TEXT, 'the words did not come back after restoring');
  return `verify ✓, redaction listed for line ${listed}; history shows null, then the words again after restore`;
});

step('History: who did what, with the words before and after.', 'edit, outside change and cite each show their words; one paragraph filters', () => {
  const h = bo.history(file);
  const e = h.find((x) => x.op === 'replace');
  must(e.changes[0].after_text === NEW_TEXT && /Paragraph number 3 has/.test(e.changes[0].before_text), 'the edit does not show its words before and after');
  must(h.some((x) => x.op === 'outside' && x.actor === 'unknown'), 'no outside change from "unknown"');
  must(h.find((x) => x.op === 'cite')?.quote === 'number 7 has', 'the cite does not show its quote');
  must(bo.history(file, hit.chunk).every((x) => x.changes.every((c) => c.chunk === hit.chunk)), 'one-paragraph history leaks other paragraphs');
  return h.map((x) => `${x.seq} ${x.actor} ${x.op}${x.changes[0] ? ` ${x.changes[0].addr}` : ''}`).join('; ');
});

if (!process.argv.includes('--no-bench')) speed();

fs.rmSync(tmp, { recursive: true, force: true });
console.log(`\n${failed.length ? `✗ ${total - failed.length}/${total} ✓. Failed:\n  ${failed.join('\n  ')}` : `✓ ${total}/${total} ✓`}`);
process.exit(failed.length ? 1 : 0);

/** Speed: time every function on a generated 1500-paragraph docx, median of 5 after one dropped warm-up run, against a budget in ms. */
function speed() {
  const PARAGRAPHS = 1500;
  const RUNS = 5;
  /** Budget in ms per step: about 5x the typical median measured on the author's machine (6 walks, 2026-12-20,
   * warm-up run dropped: first open ~58, open again ~55, find ~8, edit ~60, cite ~53, verify ~61, history ~2.4). Medians since
   * (2026-12-20, 3 walks): first open ~34-44, open again ~33-40, find ~5-9, edit ~38-42, cite ~32-37, verify ~36-38, history ~1.7,
   * so the headroom today is about 6-9x, not 5x. A budget catches a real slowdown, not a noisy machine. checkCite is about
   * 0.1 ms, so its budget is a 2 ms floor rather than 5x. */
  const BUDGET_MS = { 'first open': 300, 'open again': 280, read: 40, find: 40, edit: 300, cite: 270, checkCite: 2, verify: 310, history: 12 };
  const body = Array.from({ length: PARAGRAPHS }, (_, i) => `<w:p><w:r><w:t>Paragraph ${i + 1} has its own words alpha${i + 1} beta${i + 1} gamma${i + 1}.</w:t></w:r></w:p>`).join('');
  const median = (xs) => [...xs].sort((a, b) => a - b)[Math.floor(xs.length / 2)];
  const time = (fn) => { const t = performance.now(); fn(); return performance.now() - t; };
  /** Run `fn(ctx)` RUNS + 1 times, each on its own fresh copy of the document; drop the first (cold: module
   * loading and JIT warm-up, not the work) and return the median of the rest. `prep` is not timed. */
  const measure = (prep, fn) => median(Array.from({ length: RUNS + 1 }, () => {
    const f = path.join(tmp, `doc-${Math.random().toString(36).slice(2)}.docx`);
    fs.writeFileSync(f, miniDocx(body));
    const ctx = prep(fs.realpathSync(f));
    return time(() => fn(ctx));
  }).slice(1));
  const opened = (f) => ({ f, doc: bo.open(f, A) });
  const reopened = (f) => { bo.open(f, A); return { f }; };
  const mid = `Paragraph ${PARAGRAPHS / 2} has its own words`;
  const results = {
    'first open': measure((f) => ({ f }), ({ f }) => bo.open(f, A)),
    'open again': measure(reopened, ({ f }) => bo.open(f, A)),
    read: measure(opened, ({ doc: dd }) => bo.read(dd)),
    find: measure(opened, ({ doc: dd }) => bo.find(dd, mid)),
    edit: measure(opened, ({ doc: dd }) => bo.edit(dd, { op: 'replace', chunk: dd.ids[PARAGRAPHS / 2].id, text: 'Changed by the walk.' }, A)),
    cite: measure(opened, ({ doc: dd }) => bo.cite(dd, dd.ids[PARAGRAPHS / 2].id, 'has its own words', A)),
    checkCite: (() => {
      const f = path.join(tmp, 'cc.docx'); fs.writeFileSync(f, miniDocx(body));
      const dd = bo.open(fs.realpathSync(f), A);
      const c = bo.cite(dd, dd.ids[PARAGRAPHS / 2].id, 'has its own words', A);
      return median(Array.from({ length: RUNS }, () => time(() => { if (!bo.checkCite(c)) throw new Error('checkCite failed'); })));
    })(),
    verify: measure(reopened, ({ f }) => { if (!bo.verify(f).ok) throw new Error('verify failed'); }),
    history: measure(reopened, ({ f }) => bo.history(f)),
  };
  console.log(`\nSpeed: a ${PARAGRAPHS}-paragraph document, median of ${RUNS} runs per function, each against its budget\n`);
  console.log('function'.padEnd(12), 'median ms'.padStart(10), 'budget ms'.padStart(10));
  for (const [name, ms] of Object.entries(results)) {
    total += 1;
    const over = ms > BUDGET_MS[name];
    if (over) failed.push(`speed: ${name} took ${ms.toFixed(1)} ms, budget ${BUDGET_MS[name]} ms`);
    console.log(name.padEnd(12), ms.toFixed(1).padStart(10), String(BUDGET_MS[name]).padStart(10), over ? ' ✗ OVER BUDGET' : ' ✓');
  }
}
