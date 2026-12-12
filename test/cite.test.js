// D23: find a quote, cite it, check it offline. Every refusal leaves the file and the store untouched.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import * as bo from '../src/index.js';
import { A, sha, sandbox, fixture, refused, docXml, logLines, rawLines, logPath, miniDocx } from './helpers.js';
import { paragraphs } from '../src/docx.js';

const texts = (file) => paragraphs(docXml(file)).map((p) => p.text);

test('find: the chunks that hold the text, with their address and where the first match starts', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const t = texts(file);
  const hits = bo.find(doc, 'distinct');
  const want = t.flatMap((x, i) => (x.includes('distinct') ? [{ chunk: doc.ids[i].id, addr: `p:${i + 1}`, at: x.indexOf('distinct') }] : []));
  assert.ok(want.length > 3);
  assert.deepEqual(hits, want);
  assert.deepEqual(bo.find(doc, t[7]), [{ chunk: doc.ids[7].id, addr: 'p:8', at: 0 }], 'a whole paragraph finds its own chunk');
  assert.deepEqual(bo.find(doc, 'no such words anywhere'), []);
  assert.deepEqual(bo.find(doc, 'FIXTURE'), [], 'case-sensitive');
  assert.equal(bo.find(doc, 'Fixture')[0].at, 0);
});

test('find: reads only (no ledger line), refuses a bad needle and a stale handle, sees edits', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const n = logLines(file).length;
  for (const bad of ['', undefined, null, 5]) refused(file, () => bo.find(doc, /** @type {any} */ (bad)), /find needs a non-empty string/);
  bo.find(doc, 'Paragraph');
  assert.equal(logLines(file).length, n, 'find added a line');
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'brand new words' }, A);
  assert.deepEqual(bo.find(doc, 'brand new').map((h) => h.chunk), [doc.ids[3].id]);
  fs.appendFileSync(file, ''); // same bytes: still fresh
  const doc2 = bo.open(file, A);
  fs.writeFileSync(file, miniDocx());
  refused(file, () => bo.find(doc2, 'x'), /file changed since open/);
});

test('cite: returns the proof plus the chunk text and the quote; checkCite holds with the object alone', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const k = 3;
  const text = texts(file)[k];
  const quote = text.slice(10, 30);
  const c = bo.cite(doc, doc.ids[k].id, quote, A);
  assert.deepEqual(Object.keys(c).sort(), ['chunk', 'chunk_hash', 'doc_root', 'index', 'proof', 'quote', 'size', 'text']);
  assert.equal(c.quote, quote);
  assert.equal(c.text, text);
  assert.equal(c.chunk_hash, `sha256:${sha(text)}`);
  assert.equal(c.doc_root, doc.ids && logLines(file).at(-1).root_after);
  // a third party: only the JSON, no file, no ledger, no store
  const wire = JSON.parse(JSON.stringify(c));
  fs.rmSync(file); fs.rmSync(process.env.BAREOFFICE_HOME, { recursive: true });
  assert.equal(bo.checkCite(wire), true);
});

test('cite: a quote that is not word for word in that chunk is refused, and nothing is logged', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const t = texts(file);
  const quote = t[3].slice(0, 12);
  refused(file, () => bo.cite(doc, doc.ids[4].id, t[3].slice(0, 20), A), /quote is not in that chunk/); // right words, wrong chunk
  refused(file, () => bo.cite(doc, doc.ids[3].id, quote.toUpperCase(), A), /quote is not in that chunk/);
  refused(file, () => bo.cite(doc, doc.ids[3].id, `${quote} extra`, A), /quote is not in that chunk/);
  refused(file, () => bo.cite(doc, doc.ids[3].id, quote.replace(' ', '  '), A), /quote is not in that chunk/);
  for (const bad of ['', undefined, null, 7]) refused(file, () => bo.cite(doc, doc.ids[3].id, /** @type {any} */ (bad), A), /quote must be a non-empty string/);
  assert.equal(logLines(file).filter((l) => l.op === 'cite').length, 0);
});

test('cite line: op cite, before == after, the text part holds the quote and the chunk text, verify is clean', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const text = texts(file)[3];
  const quote = text.slice(0, 11);
  bo.cite(doc, doc.ids[3].id, quote, A);
  const line = logLines(file).at(-1);
  assert.equal(line.op, 'cite');
  assert.equal(line.actor, A.actor);
  assert.equal(line.changes[0].before, line.changes[0].after);
  assert.equal(line.quote_hash, `sha256:${sha(quote)}`, 'the quote is signed (D27)');
  assert.equal(line.text[`sha256:${sha(quote)}`], quote);
  assert.equal(line.text[`sha256:${sha(text)}`], text);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  // a cite of a whole chunk is one entry, still fine
  bo.cite(doc, doc.ids[3].id, text, A);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('cite line text: blanking the quote is redaction (verify stays ok), changing it is tampering', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const quote = texts(file)[3].slice(0, 11);
  bo.cite(doc, doc.ids[3].id, quote, A);
  const lines = rawLines(file);
  const at = lines.length - 1;
  const write = (l) => fs.writeFileSync(logPath(file), `${l.map((x) => JSON.stringify(x)).join('\n')}\n`);
  const k = `sha256:${sha(quote)}`;
  lines[at].text[k] = '';
  write(lines);
  assert.equal(bo.verify(file).ok, true);
  lines[at].text[k] = 'something else';
  write(lines);
  const v = bo.verify(file);
  assert.equal(v.ok, false);
  assert.ok(v.problems.some((p) => /tampered/.test(p)), v.problems.join('|'));
});

test('checkCite: every part of the citation matters', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const text = texts(file)[3];
  const c = bo.cite(doc, doc.ids[3].id, text.slice(0, 15), A);
  assert.equal(bo.checkCite(c), true);
  const flip = (h) => (h[0] === '0' ? '1' : '0') + h.slice(1);
  const bad = {
    'quote not in the text': { ...c, quote: 'words that are not there' },
    'quote differs by case': { ...c, quote: c.quote.toUpperCase() },
    'empty quote': { ...c, quote: '' },
    'no quote': { ...c, quote: undefined },
    'no text': { ...c, text: undefined },
    'text changed, quote still inside': { ...c, text: `${c.text}!` },
    'text swapped with a self-consistent quote': { ...c, text: 'Another paragraph', quote: 'Another' },
    'chunk hash changed': { ...c, chunk_hash: `sha256:${flip(c.chunk_hash.slice(7))}` },
    'doc root changed': { ...c, doc_root: `sha256:${flip(c.doc_root.slice(7))}` },
    'proof element changed': { ...c, proof: [flip(c.proof[0]), ...c.proof.slice(1)] },
    'proof dropped': { ...c, proof: c.proof.slice(1) },
    'chunk id changed': { ...c, chunk: 'pdeadbeef' },
    'index changed': { ...c, index: c.index + 1 },
    'quote not a string': { ...c, quote: 5 },
  };
  for (const [why, x] of Object.entries(bad)) assert.equal(bo.checkCite(/** @type {any} */ (x)), false, why);
});

// D27: the signed part carries quote_hash; the stored quote must match it, or be blank/absent (redaction).
function citeLine() {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const text = texts(file)[3];
  const quote = text.slice(0, 11);
  bo.cite(doc, doc.ids[3].id, quote, A);
  const lines = rawLines(file);
  const at = lines.length - 1;
  const write = () => fs.writeFileSync(logPath(file), `${lines.map((x) => JSON.stringify(x)).join('\n')}\n`);
  return { file, quote, text, lines, at, write, qk: `sha256:${sha(quote)}` };
}

test('D27 verify: a quote swapped for other words (key and value both rewritten, old key gone) fails', () => {
  const { file, lines, at, write, qk } = citeLine();
  delete lines[at].text[qk];
  const fake = 'forged words';
  lines[at].text[`sha256:${sha(fake)}`] = fake;
  write();
  const v = bo.verify(file);
  assert.equal(v.ok, false);
  assert.ok(v.problems.some((p) => /swapped quote/.test(p)), v.problems.join('|'));
});

test('D27 verify: a quote added next to the real one, and a changed value under the real key, both fail', () => {
  const a = citeLine();
  a.lines[a.at].text[`sha256:${sha('extra')}`] = 'extra';
  a.write();
  assert.equal(bo.verify(a.file).ok, false);
  const b = citeLine();
  b.lines[b.at].text[b.qk] = 'changed';
  b.write();
  assert.equal(bo.verify(b.file).ok, false);
});

test('D27 verify: blanking or removing the quote is redaction, ok stays true, and it is reported', () => {
  const a = citeLine();
  a.lines[a.at].text[a.qk] = '';
  a.write();
  assert.deepEqual(bo.verify(a.file), { ok: true, problems: [], redacted: [{ line: a.at + 1, hash: a.qk }] });
  const b = citeLine();
  delete b.lines[b.at].text[b.qk];
  b.write();
  assert.deepEqual(bo.verify(b.file), { ok: true, problems: [], redacted: [{ line: b.at + 1, hash: b.qk }] });
});

test('D27 verify: a cite line with no quote_hash, or a bad one, fails (it is signed, so it cannot be added later)', () => {
  const a = citeLine();
  delete a.lines[a.at].signed.quote_hash;
  a.write();
  const v = bo.verify(a.file);
  assert.equal(v.ok, false);
  assert.ok(v.problems.some((p) => /no valid quote_hash/.test(p)), v.problems.join('|'));
  const b = citeLine();
  b.lines[b.at].signed.quote_hash = 'nope';
  b.write();
  assert.ok(bo.verify(b.file).problems.some((p) => /no valid quote_hash/.test(p)));
});

test('D27 history: a cite event returns the quote only when it matches quote_hash', () => {
  const a = citeLine();
  const ev = (f) => bo.history(f).at(-1);
  assert.equal(ev(a.file).op, 'cite');
  assert.equal(ev(a.file).quote, a.quote);
  assert.equal(bo.history(a.file)[0].quote, undefined, 'only cite events carry a quote');
  a.lines[a.at].text[a.qk] = 'something else';
  a.write();
  assert.equal(ev(a.file).quote, null, 'a changed quote is never returned');
  a.lines[a.at].text[a.qk] = '';
  a.write();
  assert.equal(ev(a.file).quote, null, 'a blanked quote is null');
  delete a.lines[a.at].text[a.qk];
  a.write();
  assert.equal(ev(a.file).quote, null);
  const swap = `sha256:${sha('forged')}`;
  a.lines[a.at].text[swap] = 'forged';
  a.write();
  assert.equal(ev(a.file).quote, null, 'a swapped-in quote under its own hash is not the signed one');
});
