// Public API edges: actor, macro files, size cap, ledger text and hashes read back from disk, key handling, redaction.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath, pathToFileURL } from 'node:url';
import * as bo from '../src/index.js';
import { paragraphs, replaceText } from '../src/docx.js';
import { A, sha, sandbox, fixture, refused, snap, docXml, logPath, rawLines, filesUnder, miniDocx, bodyXml, texts, tmp, T } from './helpers.js';

test('actor: required, a non-empty string, and never "unknown" (that name is reserved for outside lines)', () => {
  const { file } = sandbox(fixture('fixture'));
  for (const bad of [undefined, null, '', 'unknown', 42, 'a\nb']) {
    refused(file, () => bo.open(file, { actor: /** @type {any} */ (bad) }), /actor must be/);
  }
  assert.throws(() => bo.open(file, /** @type {any} */ (undefined)), /actor must be/);
  const doc = bo.open(file, A);
  refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'x' }, { actor: 'unknown' }), /actor must be/);
  refused(file, () => bo.cite(doc, doc.ids[3].id, 'Paragraph', /** @type {any} */ ({})), /actor must be/);
});

test('macro files: readable, never edited (by extension, by VBA part, by content type)', () => {
  const fx = fs.readFileSync(fixture('fixture'));
  const vba = miniDocx('<w:p><w:r><w:t>hello</w:t></w:r></w:p>', {}, [{ name: 'word/vbaProject.bin', data: Buffer.from('VBA') }]);
  const ct = miniDocx('<w:p><w:r><w:t>hello</w:t></w:r></w:p>', {}, [{
    name: '[Content_Types].xml', data: Buffer.from('<Types><Override PartName="/word/document.xml" ContentType="application/vnd.ms-word.document.macroEnabled.main+xml"/></Types>'),
  }]);
  for (const [label, bytes, name] of [['.docm name', fx, 'doc.docm'], ['VBA part', vba, 'doc.docx'], ['content type', ct, 'doc.docx']]) {
    const { file } = sandbox(bytes, name);
    const doc = bo.open(file, A); // reading is fine
    assert.equal(doc.readOnly, true, label);
    const c = bo.cite(doc, doc.ids[0].id, 'e', A);
    assert.ok(bo.checkCite(c));
    for (const op of [{ op: 'replace', chunk: doc.ids[0].id, text: 'x' }, { op: 'insertAfter', chunk: doc.ids[0].id, text: 'x' }, { op: 'delete', chunk: doc.ids[0].id }]) {
      refused(file, () => bo.edit(doc, /** @type {any} */ (op), A), /macro-enabled file: edit refused/);
    }
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] }, label);
  }
  const { file } = sandbox(fx);
  assert.equal(bo.open(file, A).readOnly, false, 'a plain docx stays editable');
});

test('size cap: a file over the cap is refused before it is read, and no store is made', () => {
  const { file, home } = sandbox(fixture('fixture'));
  fs.truncateSync(file, 129 * 1024 * 1024); // sparse: costs no disk
  assert.throws(() => bo.open(file, A), /file too large/);
  assert.equal(fs.existsSync(home), false);
});

test('numeric entities survive an edit through the public API', () => {
  const { file } = sandbox(miniDocx('<w:p><w:r><w:t>Fish &#38; Chips &#8212; fresh</w:t></w:r></w:p><w:p><w:r><w:t>x</w:t></w:r></w:p>'));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[0].id, text: 'Fish & Chips — stale' }, A);
  assert.ok(docXml(file).includes('Fish &#38; Chips &#8212; stale'), docXml(file));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('insertBefore, insertAfter and delete work and keep the chain valid; an insert copies the neighbour\'s properties', () => {
  const { file } = sandbox(miniDocx('<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>'));
  const doc = bo.open(file, A);
  const [one, two] = doc.ids.map((x) => x.id);
  bo.edit(doc, { op: 'insertBefore', chunk: one, text: 'zero' }, A);
  bo.edit(doc, { op: 'insertAfter', chunk: two, text: 'three' }, A);
  bo.edit(doc, { op: 'delete', chunk: two }, A);
  assert.deepEqual(doc.ids.map((x) => x.id).slice(1, 2), [one]);
  assert.match(docXml(file), /<w:p><w:pPr><w:jc w:val="center"\/><\/w:pPr><w:r><w:t xml:space="preserve">zero<\/w:t>/);
  const h = bo.history(file);
  assert.deepEqual(h.map((e) => e.op), ['open', 'insertBefore', 'insertAfter', 'delete']);
  assert.equal(h[3].changes[0].before_text, 'two');
  assert.equal(h[3].changes[0].after_text, null);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  assert.deepEqual(bo.open(file, A).ids.map((x) => x.h).length, 3);
});

const write = (file, lines) => fs.writeFileSync(logPath(file), `${lines.map((l) => JSON.stringify(l)).join('\n')}\n`);

test('history: a tampered hash in a ledger line finds no text, and verify flags the line', () => {
  const { file, home } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'one' }, A);
  const lines = rawLines(file);
  lines[1].signed.changes[0].before = 'sha256:../../key';
  lines[1].signed.changes[0].after = 'sha256:../../key.pub';
  write(file, lines);
  const h = bo.history(file, doc.ids[3].id);
  assert.equal(h[0].changes[0].before_text, null);
  assert.equal(h[0].changes[0].after_text, null);
  assert.ok(fs.existsSync(path.join(home, 'key')));
  assert.equal(bo.verify(file).ok, false, 'and verify flags the edited line');
});

test('ledger path: a ledger moved under another document\'s name is flagged (its first line names its own path)', () => {
  const { dir, file } = sandbox(fixture('fixture'));
  const other = path.join(dir, 'other.docx');
  fs.copyFileSync(fixture('fixture'), other);
  bo.open(file, A);
  bo.open(other, A);
  fs.copyFileSync(logPath(file), logPath(other)); // other's ledger replaced by doc's
  const v = bo.verify(other);
  assert.equal(v.ok, false);
  assert.ok(v.problems.some((p) => /first line must be an open line for/.test(p)), v.problems.join('|'));
});

test('redaction: blanking or removing a text entry keeps the ledger valid, reports it as redacted, and history shows null', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'secret words' }, A);
  const key = `sha256:${sha('secret words')}`;
  const lines = rawLines(file);
  assert.equal(lines[1].text[key], 'secret words');
  // blank one entry
  lines[1].text[key] = '';
  write(file, lines);
  let v = bo.verify(file);
  assert.equal(v.ok, true, v.problems.join('|'));
  assert.deepEqual(v.problems, []);
  assert.deepEqual(v.redacted, [{ line: 2, hash: key }]);
  assert.equal(bo.history(file)[1].changes[0].after_text, null);
  // remove it altogether
  delete lines[1].text[key];
  write(file, lines);
  v = bo.verify(file);
  assert.deepEqual([v.ok, v.redacted], [true, [{ line: 2, hash: key }]]);
  // remove every text map: all of it is redacted, nothing else is wrong
  write(file, lines.map((l) => ({ signed: l.signed, sig: l.sig })));
  v = bo.verify(file);
  assert.equal(v.ok, true, v.problems.join('|'));
  assert.ok(v.redacted.length > doc.ids.length);
  assert.equal(bo.history(file)[1].changes[0].after_text, null);
  // and the document still opens and edits
  const again = bo.open(file, A);
  bo.edit(again, { op: 'replace', chunk: again.ids[4].id, text: 'after redaction' }, A);
  assert.equal(bo.verify(file).ok, true);
});

test('redaction is not a licence: a text entry that does not match its hash fails verify as tampering', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'secret words' }, A);
  const key = `sha256:${sha('secret words')}`;
  const lines = rawLines(file);
  lines[1].text[key] = 'secret word5';
  write(file, lines);
  const v = bo.verify(file);
  assert.equal(v.ok, false);
  assert.deepEqual(v.problems.length, 1, v.problems.join('|'));
  assert.match(v.problems[0], /line 2: text does not match its hash sha256:[0-9a-f]{8}.* \(tampered\)/);
  assert.equal(v.redacted, undefined);
  assert.equal(bo.history(file)[1].changes[0].after_text, null, 'a wrong text is never returned');
});

test('a text entry under a key that is not a hash fails verify', () => {
  const { file } = sandbox(fixture('fixture'));
  bo.open(file, A);
  const lines = rawLines(file);
  lines[0].text['../../key'] = 'x';
  write(file, lines);
  const v = bo.verify(file);
  assert.equal(v.ok, false);
  assert.ok(v.problems.some((p) => /line 1: text key is not a hash/.test(p)), v.problems.join('|'));
});

test('files: after open, edit and cite the store holds the key, key.pub and ONE ledger, and the doc folder holds only the doc', () => {
  const { dir, file, home } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'one' }, A);
  bo.cite(doc, doc.ids[3].id, 'one', A);
  bo.edit(doc, { op: 'insertAfter', chunk: doc.ids[3].id, text: 'two' }, A);
  bo.open(file, A);
  assert.deepEqual(filesUnder(home), ['key', 'key.pub', `${path.relative(home, logPath(file)).split(path.sep).join('/')}`].sort());
  assert.deepEqual(fs.readdirSync(dir).sort(), ['doc.docx', 'store'], 'no temp or side file next to the document');
  if (process.platform !== 'win32') assert.equal(fs.statSync(path.join(home, 'key')).mode & 0o777, 0o600); // no POSIX modes on Windows
});

test('store folders are 0700 and ledgers 0600 (D26): the home and every mirrored folder under it', { skip: process.platform === 'win32' && 'Windows has no POSIX file modes' }, () => {
  const { file, home } = sandbox(fixture('fixture'));
  bo.open(file, A);
  const dirs = [home];
  for (let d = path.dirname(logPath(file)); d !== home; d = path.dirname(d)) dirs.push(d);
  assert.ok(dirs.length > 2, 'the mirrored path has folders of its own');
  for (const d of dirs) assert.equal(fs.statSync(d).mode & 0o777, 0o700, d);
  assert.equal(fs.statSync(logPath(file)).mode & 0o777, 0o600);
});

test('two documents with the same name in different folders get separate ledgers, named by their mirrored paths', () => {
  const { file } = sandbox(fixture('fixture'));
  const sub = path.join(path.dirname(file), 'sub'); // the resolved folder: the ledger signs the real path (macOS /var)
  fs.mkdirSync(sub);
  const other = path.join(sub, 'doc.docx');
  fs.copyFileSync(fixture('special'), other);
  bo.open(file, A); bo.open(other, A);
  assert.notEqual(logPath(file), logPath(other));
  assert.ok(logPath(other).endsWith(`${path.join('sub', 'doc.docx')}.jsonl`));
  assert.equal(filesUnder(process.env.BAREOFFICE_HOME).filter((f) => f.endsWith('.jsonl')).length, 2);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  assert.deepEqual(bo.verify(other), { ok: true, problems: [] });
  assert.equal(rawLines(file)[0].signed.path, file);
  assert.equal(rawLines(other)[0].signed.path, other);
});

test('verify: a hand-damaged line of the wrong shape is named, never thrown', () => {
  const { file } = sandbox(fixture('fixture'));
  bo.open(file, A);
  bo.open(file, A);
  const lines = rawLines(file);
  const odd = { toString: 1 }; // JSON can say this; a template string cannot print it
  for (const [n, damage] of [[0, { changes: [null] }], [1, { changes: [null] }], [0, { changes: [5] }], [0, { ids: [null] }], [0, { ids: [{ id: 'p', h: odd }] }], [1, { seq: odd }]]) {
    write(file, lines.map((l, k) => (k === n ? { ...l, signed: { ...l.signed, ...damage } } : l)));
    const v = bo.verify(file);
    assert.equal(v.ok, false);
    assert.ok(v.problems.some((p) => p.startsWith(`line ${n + 1}: malformed`)), `${JSON.stringify(damage)} ${v.problems.join('|')}`);
  }
});

test('checkCite never throws on a malformed citation', () => {
  for (const bad of [{}, { doc_root: 'x', chunk: 'p', chunk_hash: 'nope', index: 0, size: 1, proof: [], text: 'a', quote: 'a' }, null, { chunk_hash: `sha256:${'0'.repeat(64)}`, index: 5, size: 2, proof: [], text: 'a', quote: 'a' }]) {
    assert.equal(bo.checkCite(/** @type {any} */ (bad)), false);
  }
});


// A text box nests its paragraphs inside the host paragraph, so "the next paragraph" after the host is inside the box.
const para = (t, more = '') => `<w:p><w:r><w:t>${t}</w:t></w:r>${more}</w:p>`;
const box = (inner) => `<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
const boxDoc = (inner) => sandbox(miniDocx(`${para('host', box(inner))}${para('tail')}`));

test('insertAfter on a text box host, with the box\'s own words: the box keeps its ID and place, the new paragraph comes after it', () => {
  const { file } = boxDoc(para('same words'));
  const doc = bo.open(file, A);
  const [host, inBox, tail] = doc.ids.map((x) => x.id);
  bo.edit(doc, { op: 'insertAfter', chunk: host, text: 'same words' }, A);
  const added = doc.ids[2].id;
  assert.deepEqual(doc.ids.map((x) => x.id), [host, inBox, added, tail]);
  assert.ok(![host, inBox, tail].includes(added));
  assert.equal(bo.history(file).at(-1).changes[0].addr, 'p:3');
  bo.edit(doc, { op: 'replace', chunk: added, text: 'changed' }, A);
  assert.deepEqual(texts(file), ['host', 'same words', 'changed', 'tail']);
  assert.match(docXml(file), /<w:txbxContent><w:p><w:r><w:t>same words<\/w:t>/, 'the text box was edited');
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  assert.deepEqual(bo.open(file, A).ids, doc.ids);
  assert.ok(bo.history(file).every((e) => e.op !== 'outside'));
});

test('insertAfter on a text box host counts past every paragraph in the box (several, a table, a box in the box)', () => {
  const table = `<w:tbl><w:tr><w:tc>${para('cell')}</w:tc></w:tr></w:tbl>`;
  const { file } = boxDoc(`${para('one', box(para('deep')))}${table}${para('two')}`);
  const doc = bo.open(file, A);
  const before = doc.ids.map((x) => x.id);
  bo.edit(doc, { op: 'insertAfter', chunk: before[0], text: 'new' }, A);
  assert.deepEqual(texts(file), ['host', 'one', 'deep', 'cell', 'two', 'new', 'tail']);
  assert.equal(bo.history(file).at(-1).changes[0].addr, 'p:6');
  assert.deepEqual(doc.ids.map((x) => x.id).filter((id) => before.includes(id)), before);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  assert.deepEqual(bo.open(file, A).ids, doc.ids);
  assert.ok(bo.history(file).every((e) => e.op !== 'outside'));
});

// D29: the signed part of an insert line records which chunk the caller pointed at.
test('D29: insert lines sign the anchor chunk and history returns it; no other op has one', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const [a, b] = [doc.ids[3].id, doc.ids[5].id];
  bo.edit(doc, { op: 'insertAfter', chunk: a, text: 'after a' }, A);
  bo.edit(doc, { op: 'insertBefore', chunk: b, text: 'before b' }, A);
  bo.edit(doc, { op: 'replace', chunk: a, text: 'replaced' }, A);
  bo.cite(doc, a, 'replaced', A);
  bo.edit(doc, { op: 'delete', chunk: b }, A);
  const want = [undefined, a, b, undefined, undefined, undefined];
  assert.deepEqual(rawLines(file).map((l) => l.signed.anchor), want);
  assert.deepEqual(rawLines(file).map((l) => 'anchor' in l.signed), want.map((x) => x !== undefined));
  assert.deepEqual(bo.history(file).map((e) => e.anchor), want);
  assert.deepEqual(bo.history(file).map((e) => 'anchor' in e), want.map((x) => x !== undefined));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('D29: altering or removing the anchor in the ledger fails verify', () => {
  for (const k of [1, 2]) {
    for (const tamper of [(s, other) => { s.anchor = other; }, (s) => { delete s.anchor; }]) {
      const { file } = sandbox(fixture('fixture'));
      const doc = bo.open(file, A);
      bo.edit(doc, { op: 'insertAfter', chunk: doc.ids[3].id, text: 'x' }, A);
      bo.edit(doc, { op: 'insertBefore', chunk: doc.ids[5].id, text: 'y' }, A);
      const lines = rawLines(file);
      assert.ok(lines[k].signed.anchor, 'the line has no anchor to tamper with');
      tamper(lines[k].signed, doc.ids[0].id);
      write(file, lines);
      const v = bo.verify(file);
      assert.equal(v.ok, false);
      assert.ok(v.problems.includes(`line ${k + 1}: bad signature`), v.problems.join('|'));
    }
  }
});

// Word saves one text box twice (mc:Choice and mc:Fallback). Changing one copy makes apps show different words, so
// neither copy is edited (D30).
const alt = (choice, fallback) => `<w:r><mc:AlternateContent><mc:Choice Requires="wps">${choice}</mc:Choice>${fallback === undefined ? '' : `<mc:Fallback>${fallback}</mc:Fallback>`}</mc:AlternateContent></w:r>`;
const altDoc = (content) => sandbox(miniDocx(`${para('host', content)}${para('tail')}`));
const TWIN = /paragraph is in a text box that Word saved twice: edit refused, change it in Word/;
const fourOps = (chunk) => [
  { op: 'replace', chunk, text: 'changed' }, { op: 'insertAfter', chunk, text: 'changed' },
  { op: 'insertBefore', chunk, text: 'changed' }, { op: 'delete', chunk },
];
const allRefused = (file, doc, i) => {
  for (const op of fourOps(doc.ids[i].id)) refused(file, () => bo.edit(doc, op, A), TWIN);
};

test('D30: every edit on either copy of a text box saved twice is refused, file and ledger unchanged', () => {
  // two paragraphs per copy, so a delete is not already stopped by the last-paragraph-in-a-box rule
  const inner = para('Price 10') + para('each');
  const { file } = altDoc(alt(box(inner), box(inner)));
  const doc = bo.open(file, A);
  assert.deepEqual(texts(file), ['host', 'Price 10', 'each', 'Price 10', 'each', 'tail']);
  for (const i of [1, 2, 3, 4]) allRefused(file, doc, i);
});

test('D30: find and cite still work on a twin, and inserts around the paragraph that holds it still work', () => {
  const { file } = altDoc(alt(box(para('Price 10')), box(para('Price 10'))));
  const doc = bo.open(file, A);
  const [host, one, two, tail] = doc.ids.map((x) => x.id);
  assert.deepEqual(bo.find(doc, 'Price').map((h) => h.chunk), [one, two]);
  assert.ok(bo.checkCite(bo.cite(doc, two, 'Price 10', A)));
  bo.edit(doc, { op: 'insertBefore', chunk: host, text: 'above' }, A);
  bo.edit(doc, { op: 'insertAfter', chunk: host, text: 'below' }, A);
  bo.edit(doc, { op: 'replace', chunk: tail, text: 'end' }, A);
  assert.deepEqual(texts(file), ['above', 'host', 'Price 10', 'Price 10', 'below', 'end']);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  assert.deepEqual(bo.open(file, A).ids, doc.ids);
});

test('D30: an AlternateContent with paragraphs in one branch only, or in none, is not a twin', () => {
  const shape = '<v:shape/>';
  for (const content of [
    alt(box(para('only')), shape), alt(shape, box(para('only'))), alt(box(para('only'))),
    `${alt(box(para('only')), '')}`.replace('<mc:Fallback></mc:Fallback>', '<mc:Fallback/>'),
  ]) {
    const { file } = altDoc(content);
    const doc = bo.open(file, A);
    bo.edit(doc, { op: 'replace', chunk: doc.ids[1].id, text: 'changed' }, A);
    assert.deepEqual(texts(file), ['host', 'changed', 'tail'], content);
  }
  // a picture or shape (no paragraphs) next to a plain box, and a self-closed one, affect nothing
  const { file } = altDoc(`${alt(shape, shape)}<mc:AlternateContent/>${box(para('plain'))}`);
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[1].id, text: 'changed' }, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[2].id, text: 'end' }, A);
  assert.deepEqual(texts(file), ['host', 'changed', 'end']);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('D30: a table inside a twin box is refused too', () => {
  const table = `<w:tbl><w:tr><w:tc>${para('cell')}${para('cell two')}</w:tc></w:tr></w:tbl>${para('closing')}`;
  const { file } = altDoc(alt(box(table), box(table)));
  const doc = bo.open(file, A);
  assert.deepEqual(texts(file), ['host', 'cell', 'cell two', 'closing', 'cell', 'cell two', 'closing', 'tail']);
  for (let i = 1; i <= 6; i += 1) allRefused(file, doc, i);
});

test('D30: nested AlternateContent: a twin anywhere around a paragraph refuses it, its neighbours stay editable', () => {
  // a twin inside an outer AlternateContent that has one branch: only the inner twin is refused
  let { file } = altDoc(alt(box(`${para('mid', alt(box(para('in')), box(para('in'))))}${para('free')}`)));
  let doc = bo.open(file, A);
  assert.deepEqual(texts(file), ['host', 'mid', 'in', 'in', 'free', 'tail']);
  allRefused(file, doc, 2);
  allRefused(file, doc, 3);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[4].id, text: 'changed' }, A);
  // one-branch AlternateContents inside an outer twin: everything in the twin is refused
  const inner = para('mid', alt(box(para('in'))));
  ({ file } = altDoc(alt(box(inner), box(inner))));
  doc = bo.open(file, A);
  for (let i = 1; i <= 4; i += 1) allRefused(file, doc, i);
  // the outer branches' only paragraphs sit inside inner AlternateContents: the outer one is still a twin
  ({ file } = altDoc(alt(alt(box(para('a'))), alt(box(para('a'))))));
  doc = bo.open(file, A);
  allRefused(file, doc, 1);
  allRefused(file, doc, 2);
});

test('D30: stray or unclosed mc tags do not make open refuse a file', () => {
  for (const content of ['</mc:AlternateContent>', '<mc:Fallback>', '<mc:AlternateContent><mc:Choice>', '<mc:Choice <w:br/>']) {
    const { file } = altDoc(content);
    assert.equal(bo.open(file, A).ids.length, 2, content);
  }
});

// The same words saved twice inside ONE paragraph: both branches are read as its text, so a replace would split the
// new words between the copies (D30). Only those words are refused; the rest of the line is editable (D32).
const SAVED_TWICE = /the change touches text that Word fills in or keeps in a special form \(a field, a form box, an emoji\): replace refused/;

test('D30: replace that touches text inside an AlternateContent is refused; the other ops still work', () => {
  const run = (s) => `<w:r><w:t>${s}</w:t></w:r>`;
  const cases = {
    'both branches': [alt('<w:t>Total 10</w:t>', '<w:t>Total 10</w:t>'), 'Total 20'],
    'emoji: symbol in Choice, text in Fallback': [`${run('Hi ')}${alt('<w16se:symEx w16se:font="x" w16se:char="1F60A"/>', '<w:t>😊</w:t>')}`, 'Bye'],
    'Choice only': [alt('<w:t>Total 10</w:t>'), 'Total 20'],
    'nested, text in the outer one, after the inner one': [alt(`${alt('<w:drawing/>')}<w:t>ten</w:t>`), 'twenty'],
    'second of two AlternateContents': [`${alt('<w:drawing/>')}${run('x')}${alt('<w:t>ten</w:t>')}`, 'xtwenty'],
  };
  for (const [label, [content, next]] of Object.entries(cases)) {
    const { file } = sandbox(miniDocx(`<w:p>${content}</w:p>${para('tail')}`));
    const doc = bo.open(file, A);
    const [id] = doc.ids.map((x) => x.id);
    const [text] = texts(file);
    refused(file, () => bo.edit(doc, { op: 'replace', chunk: id, text: next }, A), SAVED_TWICE);
    assert.ok(bo.checkCite(bo.cite(doc, id, text, A)), label);
    assert.equal(bo.find(doc, text)[0].chunk, id, label);
    bo.edit(doc, { op: 'insertBefore', chunk: id, text: 'above' }, A);
    bo.edit(doc, { op: 'insertAfter', chunk: id, text: 'below' }, A);
    assert.deepEqual(texts(file), ['above', text, 'below', 'tail'], label);
    bo.edit(doc, { op: 'delete', chunk: id }, A);
    assert.ok(!docXml(file).includes('AlternateContent'), `${label}: both copies go`);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] }, label);
  }
});

test('D30: replace still works where the AlternateContent carries none of the paragraph text', () => {
  const font = '<mc:AlternateContent><mc:Choice Requires="w16se"><w:rFonts w:ascii="A"/></mc:Choice><mc:Fallback><w:rFonts w:ascii="B"/></mc:Fallback></mc:AlternateContent>';
  const cases = {
    picture: `${alt('<w:drawing/>', '<w:pict/>')}<w:r><w:t>old</w:t></w:r>`,
    'font choice in rPr': `<w:r><w:rPr>${font}</w:rPr><w:t>old</w:t></w:r>`,
    'font choice in pPr': `<w:pPr><w:rPr>${font}</w:rPr></w:pPr><w:r><w:t>old</w:t></w:r>`,
    'between two text runs': `<w:r><w:t>o</w:t></w:r>${alt('<w:drawing/>', '<w:pict/>')}<w:r><w:t>ld</w:t></w:r>`,
    'self-closed': '<mc:AlternateContent/><w:r><w:t>old</w:t></w:r>',
    'a tab inside, beside the text': `<w:r><w:t>old</w:t></w:r>${alt('<w:tab />')}`,
  };
  for (const [label, content] of Object.entries(cases)) {
    const { file } = sandbox(miniDocx(`<w:p>${content}</w:p>${para('tail')}`));
    const doc = bo.open(file, A);
    // a picture saved twice between two runs is not crossed (D32): only the words after it change
    const next = texts(file)[0].replace(label === 'between two text runs' ? 'ld' : 'old', 'new');
    bo.edit(doc, { op: 'replace', chunk: doc.ids[0].id, text: next }, A);
    bo.edit(doc, { op: 'replace', chunk: doc.ids[1].id, text: 'end' }, A);
    assert.deepEqual(texts(file), [next, 'end'], label);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] }, label);
  }
});

// Unbalanced XML: the reader ignores the stray tag and marks nothing, but no edit of the file is written (D31).
test('D30: a stray or unclosed mc tag does not mark or break its paragraph or a neighbour', () => {
  const cases = {
    'stray close': `<w:p></mc:AlternateContent><w:r><w:t>old</w:t></w:r></w:p>${para('tail')}`,
    'unclosed open': `<w:p><mc:AlternateContent><mc:Choice><w:r><w:t>old</w:t></w:r></w:p>${para('tail')}`,
    'closed in another paragraph': '<w:p><mc:AlternateContent><w:r><w:t>old</w:t></w:r></w:p><w:p><w:r><w:t>tail</w:t></w:r></mc:AlternateContent></w:p>',
  };
  for (const [label, body] of Object.entries(cases)) {
    const xml = bodyXml(body);
    const ps = paragraphs(xml);
    assert.deepEqual(ps.map((p) => [p.text, p.twin]), [['old', false], ['tail', false]], label);
    assert.deepEqual(paragraphs(replaceText(xml, ps[1], 'c')).map((p) => p.text), ['old', 'c'], label);
    const { file } = sandbox(miniDocx(body));
    const doc = bo.open(file, A);
    refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[1].id, text: 'c' }, A), /already has broken tags/);
  }
});

// ---- read
const three = `${para('alpha')}<w:p><w:r><w:t>Name:</w:t><w:tab/><w:t>Ann</w:t></w:r></w:p>${para('gamma')}`;

test('read: all or from..to (counted from 1, both inclusive), with chunk ID and address; it writes nothing', () => {
  const { file } = sandbox(miniDocx(three));
  const doc = bo.open(file, A);
  const all = doc.ids.map((x, k) => ({ chunk: x.id, addr: `p:${k + 1}`, text: ['alpha', 'Name:\tAnn', 'gamma'][k] }));
  const before = snap(file);
  assert.deepEqual(bo.read(doc), all);
  assert.deepEqual(bo.read(doc, 2), all.slice(1));
  assert.deepEqual(bo.read(doc, 2, 2), all.slice(1, 2));
  assert.deepEqual(bo.read(doc, 1, 2), all.slice(0, 2));
  assert.deepEqual(bo.read(doc, undefined, 1), all.slice(0, 1));
  assert.deepEqual(bo.read(doc, 2, 99), all.slice(1), 'to past the end stops at the end');
  assert.deepEqual(bo.read(doc, 4), []);
  assert.deepEqual(bo.read(doc, 9, 12), []);
  for (const [from, to] of [[0], [-1], [1.5], ['1'], [null], [NaN], [Infinity], [1, 0], [1, 2.5], [1, null], [1, '2'], [3, 2]]) {
    assert.throws(() => bo.read(doc, /** @type {any} */ (from), /** @type {any} */ (to)), /read needs whole numbers/, `${from}..${to}`);
  }
  assert.deepEqual(snap(file), before, 'read writes nothing: no ledger line, no file change');
});

test('read: refuses a file changed since open; works on macro files and with tracked changes', () => {
  const { file } = sandbox(miniDocx(three));
  const doc = bo.open(file, A);
  fs.writeFileSync(file, miniDocx(para('other')));
  refused(file, () => bo.read(doc), /file changed since open/);
  const macro = sandbox(miniDocx(para('in a macro file')), 'doc.docm');
  assert.deepEqual(bo.read(bo.open(macro.file, A)).map((x) => x.text), ['in a macro file']);
  const tracked = sandbox(miniDocx(`<w:p><w:ins w:id="1" w:author="x"><w:r><w:t>added</w:t></w:r></w:ins><w:del w:id="2" w:author="x"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>`));
  assert.deepEqual(bo.read(bo.open(tracked.file, A)).map((x) => x.text), ['added']);
});

// ---- many edits in one call
/** The four ops over the fixture, the same chunk edited twice among them. `ids` are the chunk IDs at open. */
const mixed = (ids) => [
  { op: 'replace', chunk: ids[3], text: 'first version' },
  { op: 'insertAfter', chunk: ids[3], text: 'below three' },
  { op: 'insertBefore', chunk: ids[5], text: 'above five' },
  { op: 'delete', chunk: ids[7] },
  { op: 'replace', chunk: ids[3], text: 'second version' },
];

/** Run `fn`, calling `each` with the temp file's bytes just before every atomic rename onto `file`. */
function onWrite(file, each, fn) {
  const rename = fs.renameSync;
  fs.renameSync = (a, b) => { if (b === file) each(fs.readFileSync(a)); return rename(a, b); };
  try { return fn(); } finally { fs.renameSync = rename; }
}

test('a list: all four ops in order, one ledger line each with the hash of the file really written, under one lock', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const ids = doc.ids.map((x) => x.id);
  const lock = `${logPath(file)}.lock`;
  const written = [];
  let released = 0;
  const rm = fs.rmSync;
  fs.rmSync = (p, ...r) => { if (p === lock) released += 1; return rm(p, ...r); };
  try {
    onWrite(file, (b) => { assert.ok(fs.existsSync(lock)); written.push(`sha256:${sha(b)}`); }, () => assert.equal(bo.edit(doc, mixed(ids), A), undefined));
  } finally { fs.rmSync = rm; }
  assert.equal(released, 1, 'the lock is taken once for the whole list');
  assert.equal(written.length, 5);
  assert.deepEqual(rawLines(file).slice(1).map((l) => l.signed.file_after), written);
  assert.equal(written.at(-1), `sha256:${sha(fs.readFileSync(file))}`);
  assert.equal(`sha256:${doc.fileHash}`, written.at(-1));
  const h = bo.history(file);
  assert.deepEqual(h.map((e) => e.op), ['open', 'replace', 'insertAfter', 'insertBefore', 'delete', 'replace']);
  assert.deepEqual(h.map((e) => e.anchor), [undefined, undefined, ids[3], ids[5], undefined, undefined]);
  assert.equal(h[5].changes[0].before_text, 'first version', 'the second replace saw the first');
  assert.equal(h[5].changes[0].after_text, 'second version');
  const now = bo.read(doc);
  assert.deepEqual(now.slice(3, 7).map((x) => x.text), ['second version', 'below three', texts(fixture('fixture'))[4], 'above five']);
  assert.ok(!doc.ids.some((x) => x.id === ids[7]));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  assert.deepEqual(bo.open(file, A).ids, doc.ids);
  assert.ok(bo.history(file).every((e) => e.op !== 'outside'));
});

test('a list writes the same file as the same edits made one by one', () => {
  const run = (go) => {
    const { file } = sandbox(fixture('fixture'));
    const doc = bo.open(file, A);
    go(doc, mixed(doc.ids.map((x) => x.id)));
    return { xml: docXml(file), bytes: sha(fs.readFileSync(file)), ids: doc.ids.map((x) => x.h) };
  };
  assert.deepEqual(run((doc, ops) => bo.edit(doc, ops, A)), run((doc, ops) => { for (const op of ops) bo.edit(doc, op, A); }));
});

test('a list: two insertAfter on one chunk land in reverse order', () => {
  const { file } = sandbox(miniDocx(`${para('host')}${para('tail')}`));
  const doc = bo.open(file, A);
  const host = doc.ids[0].id;
  bo.edit(doc, [{ op: 'insertAfter', chunk: host, text: 'one' }, { op: 'insertAfter', chunk: host, text: 'two' }], A);
  assert.deepEqual(texts(file), ['host', 'two', 'one', 'tail']);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('a list: one bad edit at any position refuses all of them, names it, and leaves file, store and handle as they were', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const ids = doc.ids.map((x) => x.id);
  const bad = [
    [{ op: 'replace', chunk: 'p00000000', text: 'x' }, 'no such chunk: p00000000'],
    [{ op: 'insertAfter', chunk: ids[9], text: 'a\nb' }, 'new text has a line break: not in v1'],
    [{ op: 'move', chunk: ids[9] }, 'unknown op: move'],
  ];
  const held = structuredClone(doc);
  for (const [op, message] of bad) {
    for (let n = 0; n < 5; n += 1) {
      const ops = mixed(ids).slice(0, 4);
      ops.splice(n, 0, /** @type {any} */ (op));
      refused(file, () => bo.edit(doc, ops, A), new RegExp(`^Error: edit ${n + 1} of 5: ${message}$`));
      assert.deepEqual(doc, held, `position ${n + 1}: the handle changed`);
    }
  }
  bo.edit(doc, mixed(ids), A); // the same handle still works
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('a list: a chunk deleted earlier in it cannot be edited; an empty list is refused', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const id = doc.ids[3].id;
  refused(file, () => bo.edit(doc, [{ op: 'delete', chunk: id }, { op: 'replace', chunk: id, text: 'x' }], A), new RegExp(`edit 2 of 2: no such chunk: ${id}`));
  refused(file, () => bo.edit(doc, [], A), /the list is empty/);
});

// ---------------------------------------------------------------- move (D42)
const P = (inner) => `<w:p>${inner}</w:p>`;
/** A paragraph told apart from every other by its indent, whatever its words. */
const ind = (text, k) => `<w:p><w:pPr><w:ind w:left="${k}"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const five = () => miniDocx(['one', 'two', 'three', 'four', 'five'].map(ind).join(''));
const paraXml = (file) => paragraphs(docXml(file)).map((p) => docXml(file).slice(p.start, p.end));
const mv = (op, chunk, anchor) => ({ op, chunk, anchor });

test('move: up, down, to the first and the last place, and a neighbour swap, by both ops; ID, look and history go along', () => {
  // [op, which, next to which, the order afterwards]
  const cases = [
    ['moveBefore', 3, 1, [0, 3, 1, 2, 4]], ['moveAfter', 3, 0, [0, 3, 1, 2, 4]], // up
    ['moveBefore', 1, 4, [0, 2, 3, 1, 4]], ['moveAfter', 1, 3, [0, 2, 3, 1, 4]], // down
    ['moveBefore', 2, 0, [2, 0, 1, 3, 4]], ['moveBefore', 4, 0, [4, 0, 1, 2, 3]], // first
    ['moveAfter', 2, 4, [0, 1, 3, 4, 2]], ['moveAfter', 0, 4, [1, 2, 3, 4, 0]], // last
    ['moveAfter', 1, 2, [0, 2, 1, 3, 4]], ['moveBefore', 2, 1, [0, 2, 1, 3, 4]], // swap
  ];
  for (const [op, k, a, order] of cases) {
    const label = `${op} ${k} ${a}`;
    const { file } = sandbox(five());
    const doc = bo.open(file, A);
    const ids = doc.ids.map((x) => x.id);
    const raw = paraXml(file);
    bo.edit(doc, { op: 'replace', chunk: ids[k], text: 'moving' }, A);
    raw[k] = paraXml(file)[k];
    bo.edit(doc, mv(op, ids[k], ids[a]), A);
    assert.equal(docXml(file), bodyXml(order.map((i) => raw[i]).join('')), label); // byte for byte, everything else in place
    assert.deepEqual(doc.ids.map((x) => x.id), order.map((i) => ids[i]), label);
    bo.edit(doc, { op: 'replace', chunk: ids[k], text: 'moved' }, A);
    const [from, to] = [`p:${k + 1}`, `p:${order.indexOf(k) + 1}`];
    const h = bo.history(file, ids[k]);
    assert.deepEqual(h.map((e) => [e.op, e.anchor, e.changes.map((c) => [c.addr, c.before_text, c.after_text])]), [
      ['replace', undefined, [[from, ['one', 'two', 'three', 'four', 'five'][k], 'moving']]],
      [op, ids[a], [[from, 'moving', null], [to, null, 'moving']]],
      ['replace', undefined, [[to, 'moving', 'moved']]],
    ], label);
    const line = rawLines(file)[2].signed;
    const hash = `sha256:${sha('moving')}`;
    assert.deepEqual([line.op, line.anchor, line.changes], [op, ids[a], [{ chunk: ids[k], addr: from, before: hash, after: null }, { chunk: ids[k], addr: to, before: null, after: hash }]], label);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] }, label);
    assert.deepEqual(bo.open(file, A).ids, doc.ids, label);
    assert.ok(bo.history(file).every((e) => e.op !== 'outside'), label);
  }
});

test('move: everything on the short list goes over byte for byte, list numbering included', () => {
  const rich = '<w:p w14:paraId="1A2B" w:rsidR="00AB"><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="3"/></w:numPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs><w:rPr><w:b/><w14:ligatures w14:val="all"/></w:rPr></w:pPr>'
    + '<w:bookmarkStart w:id="4" w:name="here"/><w:proofErr w:type="spellStart"/><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:lastRenderedPageBreak/><w:t xml:space="preserve">Fish &#38; chips </w:t><w:tab/><w:t>a</w:t><w:br/><w:br w:type="page"/><w:cr/><w:noBreakHyphen/><w:t/></w:r><w:proofErr w:type="spellEnd"/>'
    + '<w:hyperlink r:id="rId5"><w:r><w:t>link</w:t></w:r></w:hyperlink><w:bookmarkEnd w:id="4"/><!-- kept --><w:r/></w:p>';
  const plain = P(T('plain'));
  const { file } = sandbox(miniDocx(`${rich}${plain}<w:p/><w:sectPr/>`));
  const doc = bo.open(file, A);
  const ids = doc.ids.map((x) => x.id);
  bo.edit(doc, mv('moveAfter', ids[0], ids[2]), A); // after the last paragraph, before the body's own section
  assert.equal(docXml(file), bodyXml(`${plain}<w:p/>${rich}<w:sectPr/>`));
  bo.edit(doc, mv('moveBefore', ids[2], ids[1]), A); // an empty, self-closed paragraph moves too
  assert.equal(docXml(file), bodyXml(`<w:p/>${plain}${rich}<w:sectPr/>`));
  assert.deepEqual(doc.ids.map((x) => x.id), [ids[2], ids[1], ids[0]]);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('move: identical paragraphs keep their own IDs, told apart by the XML that moved', () => {
  const { file } = sandbox(miniDocx([ind('same', 1), ind('a', 2), ind('same', 3), ind('b', 4), ind('same', 5)].join('')));
  const doc = bo.open(file, A);
  const ids = doc.ids.map((x) => x.id);
  const raw = paraXml(file);
  const check = (order) => {
    assert.deepEqual(doc.ids.map((x) => x.id), order.map((i) => ids[i]));
    assert.deepEqual(paraXml(file), order.map((i) => raw[i]));
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  };
  bo.edit(doc, mv('moveAfter', ids[0], ids[3]), A); check([1, 2, 3, 0, 4]);
  bo.edit(doc, mv('moveBefore', ids[4], ids[2]), A); check([1, 4, 2, 3, 0]);
});

test('move: twins with the very same XML swapped change nothing in the file, so it is refused; apart, they move', () => {
  const { file } = sandbox(miniDocx(`${P(T('same'))}${P(T('same'))}${P(T('x'))}${P(T('same'))}`));
  const doc = bo.open(file, A);
  const ids = doc.ids.map((x) => x.id);
  refused(file, () => bo.edit(doc, mv('moveAfter', ids[0], ids[1]), A), /^Error: edit changes nothing$/);
  refused(file, () => bo.edit(doc, mv('moveBefore', ids[1], ids[0]), A), /^Error: edit changes nothing$/);
  bo.edit(doc, mv('moveBefore', ids[3], ids[0]), A);
  assert.deepEqual(doc.ids.map((x) => x.id), [ids[3], ids[0], ids[1], ids[2]]);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('move: onto itself or to where it already is is refused, whatever stands between the two paragraphs', () => {
  const { file } = sandbox(miniDocx(`${P(T('one'))}\n <w:bookmarkEnd w:id="0"/> ${P(T('two'))}`));
  const doc = bo.open(file, A);
  const [one, two] = doc.ids.map((x) => x.id);
  const held = structuredClone(doc);
  for (const [op, chunk, anchor] of [['moveAfter', one, one], ['moveBefore', one, one], ['moveAfter', two, one], ['moveBefore', one, two]]) {
    refused(file, () => bo.edit(doc, mv(op, chunk, anchor), A), /^Error: edit changes nothing$/);
  }
  assert.deepEqual(doc, held);
});

test('move: "anchor" and "text" where they do not belong, and unknown chunks, are refused', () => {
  const { file } = sandbox(five());
  const doc = bo.open(file, A);
  const [a, b] = doc.ids.map((x) => x.id);
  for (const [op, why] of [
    [mv('moveAfter', 'p00000000', a), /^Error: no such chunk: p00000000$/],
    [mv('moveAfter', a, 'p00000000'), /^Error: no such chunk: p00000000$/],
    [{ op: 'moveBefore', chunk: a }, /^Error: moveBefore needs "anchor", the chunk ID to put the paragraph next to$/],
    [{ ...mv('moveAfter', a, b), text: 'one' }, /^Error: moveAfter takes no "text": the paragraph moves as it is$/],
    [{ op: 'replace', chunk: a, text: 'x', anchor: b }, /^Error: "anchor" is only for moveAfter and moveBefore, not replace$/],
    [{ op: 'insertAfter', chunk: a, text: 'x', anchor: b }, /not insertAfter$/],
    [{ op: 'delete', chunk: a, anchor: b }, /not delete$/],
  ]) refused(file, () => bo.edit(doc, /** @type {any} */ (op), A), why);
});

test('move: in a list with the other ops, the same file as one by one; one bad op refuses the whole list', () => {
  const run = (apply) => {
    const { file } = sandbox(five());
    const doc = bo.open(file, A);
    const [a, b, c, d, e] = doc.ids.map((x) => x.id);
    apply(doc, [mv('moveAfter', a, c), { op: 'replace', chunk: a, text: 'ONE' }, { op: 'insertBefore', chunk: a, text: 'new' }, mv('moveBefore', e, b),
      { op: 'delete', chunk: c }, mv('moveAfter', a, d), mv('moveAfter', b, d)]);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
    return { xml: docXml(file), at: doc.ids.map((x) => [a, b, c, d, e].indexOf(x.id)), ops: bo.history(file).map((h) => h.op) };
  };
  const listed = run((doc, ops) => bo.edit(doc, ops, A));
  assert.deepEqual(listed, run((doc, ops) => { for (const op of ops) bo.edit(doc, op, A); }));
  assert.deepEqual(listed.at, [4, -1, 3, 1, 0]);
  const { file } = sandbox(five());
  const doc = bo.open(file, A);
  const [a, b] = doc.ids.map((x) => x.id);
  const held = structuredClone(doc);
  refused(file, () => bo.edit(doc, [mv('moveAfter', a, b), { op: 'delete', chunk: a }, mv('moveAfter', b, a)], A), new RegExp(`^Error: edit 3 of 3: no such chunk: ${a}$`));
  refused(file, () => bo.edit(doc, [{ op: 'replace', chunk: a, text: 'x' }, mv('moveAfter', b, a)], A), /^Error: edit 2 of 2: edit changes nothing$/);
  assert.deepEqual(doc, held);
});

test('move: many random moves; the order is that of a plain array every time, and the log verifies', () => {
  let seed = 7;
  const rnd = (n) => { seed = (seed * 48271) % 2147483647; return seed % n; };
  const words = ['same', 'same', 'other', ''];
  const { file } = sandbox(miniDocx(`${Array.from({ length: 12 }, (_, k) => ind(words[k % 4], k)).join('')}<w:sectPr/>`));
  const doc = bo.open(file, A);
  let model = doc.ids.map((x, k) => ({ id: x.id, raw: paraXml(file)[k] }));
  let done = 0;
  while (done < 150) {
    const [i, a, side] = [rnd(12), rnd(12), rnd(2)];
    const next = model.filter((_, k) => k !== i);
    const spot = i === a ? i : next.indexOf(model[a]) + (side ? 1 : 0);
    const op = mv(side ? 'moveAfter' : 'moveBefore', model[i].id, model[a].id);
    if (spot === i) { assert.throws(() => bo.edit(doc, op, A), /edit changes nothing/); continue; }
    next.splice(spot, 0, model[i]);
    bo.edit(doc, op, A);
    model = next;
    done += 1;
    assert.deepEqual(doc.ids.map((x) => x.id), model.map((m) => m.id), `move ${done}`);
    assert.equal(docXml(file), bodyXml(`${model.map((m) => m.raw).join('')}<w:sectPr/>`), `move ${done}`);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] }, `move ${done}`);
  }
  assert.deepEqual(bo.open(file, A).ids, doc.ids);
});

// ---------------------------------------------------------------- version (D43), malformed lines
const { version: VERSION } = JSON.parse(fs.readFileSync(new URL('../package.json', import.meta.url), 'utf8'));

test('D43: every open line, and no other, is signed with the version; history gives it back', () => {
  const { file } = sandbox(five());
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[0].id, text: 'x' }, A);
  bo.cite(doc, doc.ids[0].id, 'x', A);
  bo.open(file, A);
  const want = [VERSION, undefined, undefined, VERSION];
  assert.deepEqual(rawLines(file).map((l) => l.signed.version), want);
  assert.deepEqual(bo.history(file).map((e) => e.version), want);
  assert.deepEqual(bo.history(file).map((e) => 'version' in e), want.map((v) => v !== undefined));
  const lines = rawLines(file);
  lines[3].signed.version = '9.9.9';
  write(file, lines);
  assert.deepEqual(bo.verify(file).problems, ['line 4: bad signature']);
});

test('history and open: a line that is JSON but not a ledger line is named, with no TypeError', () => {
  const bad = [(l) => '{}', () => 'null', () => '7', (l) => ({ ...l, sig: undefined }), (l) => ({ ...l, signed: { ...l.signed, changes: {} } }),
    (l) => ({ ...l, signed: { ...l.signed, changes: [null] } }), (l) => ({ ...l, signed: { ...l.signed, seq: {} } })];
  for (const [n, change] of [...bad.map((c) => [1, c]), [0, (l) => ({ ...l, signed: { ...l.signed, ids: [null] } })]]) {
    const { file } = sandbox(five());
    const doc = bo.open(file, A);
    bo.edit(doc, { op: 'replace', chunk: doc.ids[0].id, text: 'x' }, A);
    const lines = fs.readFileSync(logPath(file), 'utf8').trim().split('\n');
    const made = change(JSON.parse(lines[n]));
    lines[n] = typeof made === 'string' ? made : JSON.stringify(made);
    fs.writeFileSync(logPath(file), `${lines.join('\n')}\n`);
    const why = new RegExp(`^Error: ledger line ${n + 1} is malformed: run verify$`);
    assert.throws(() => bo.history(file), why, lines[n].slice(0, 80));
    refused(file, () => bo.open(file, A), why);
    assert.ok(bo.verify(file).problems.some((p) => p.startsWith(`line ${n + 1}: malformed`)));
  }
});

// ---------------------------------------------------------------- ledgers across versions
const ROOT = fileURLToPath(new URL('../', import.meta.url));
const git = (args) => execFileSync('git', ['-C', ROOT, ...args], { stdio: ['ignore', 'pipe', 'ignore'] });
// a shallow clone, as CI makes, has no tags
const OLD = (() => { try { return git(['ls-tree', '-r', '--name-only', 'v0.1.0', 'src', 'package.json']).toString().trim().split('\n'); } catch { return null; } })();

test('a ledger made by 0.1.0 verifies and takes new lines, and 0.1.0 verifies one with a move in it', { skip: !OLD && 'no v0.1.0 tag here' }, async () => {
  const dir = tmp();
  for (const f of OLD) { fs.mkdirSync(path.dirname(path.join(dir, f)), { recursive: true }); fs.writeFileSync(path.join(dir, f), git(['show', `v0.1.0:${f}`])); }
  const old = await import(pathToFileURL(path.join(dir, 'src', 'index.js')).href);
  const { file } = sandbox(five());
  const before = old.open(file, A);
  old.edit(before, { op: 'replace', chunk: before.ids[0].id, text: 'by 0.1.0' }, A);
  const doc = bo.open(file, A);
  assert.deepEqual(doc.ids, before.ids);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  bo.edit(doc, mv('moveAfter', doc.ids[0].id, doc.ids[3].id), A);
  assert.deepEqual(bo.history(file).map((e) => [e.op, e.version]), [['open', undefined], ['replace', undefined], ['open', VERSION], ['moveAfter', undefined]]);
  assert.deepEqual(old.verify(file), { ok: true, problems: [] });
  const again = old.open(file, A);
  assert.deepEqual(again.ids, doc.ids);
  old.edit(again, { op: 'replace', chunk: again.ids[3].id, text: 'by 0.1.0 again' }, A);
  assert.deepEqual(old.verify(file), { ok: true, problems: [] });
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('a ledger made by 0.1.0 is continued with tracked edits', { skip: !OLD && 'no v0.1.0 tag here' }, async () => {
  const dir = tmp();
  for (const f of OLD) { fs.mkdirSync(path.dirname(path.join(dir, f)), { recursive: true }); fs.writeFileSync(path.join(dir, f), git(['show', `v0.1.0:${f}`])); }
  const old = await import(pathToFileURL(path.join(dir, 'src', 'index.js')).href);
  const settings = [{ name: 'word/settings.xml', data: Buffer.from('<w:settings><w:trackRevisions/></w:settings>') }];
  const { file } = sandbox(miniDocx(['one', 'two', 'three'].map(ind).join(''), {}, settings));
  const first = old.open(file, A);
  old.edit(first, { op: 'replace', chunk: first.ids[0].id, text: 'by 0.1.0' }, A);
  const doc = bo.open(file, A);
  assert.deepEqual(doc.ids, first.ids);
  bo.edit(doc, [{ op: 'replace', chunk: doc.ids[0].id, text: 'tracked' }, { op: 'delete', chunk: doc.ids[1].id }], A);
  assert.deepEqual(bo.history(file).map((e) => e.op), ['open', 'replace', 'open', 'replace', 'delete']);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  assert.deepEqual(old.verify(file), { ok: true, problems: [] });
});

test('a ledger made by 0.1.0 with a paragraph now read differently: every edit is refused, on that paragraph and on others', { skip: !OLD && 'no v0.1.0 tag here' }, async () => {
  const dir = tmp();
  for (const f of OLD) { fs.mkdirSync(path.dirname(path.join(dir, f)), { recursive: true }); fs.writeFileSync(path.join(dir, f), git(['show', `v0.1.0:${f}`])); }
  const old = await import(pathToFileURL(path.join(dir, 'src', 'index.js')).href);
  const run = (words) => `<w:r><w:t>${words}</w:t></w:r>`;
  const gt = '<w:p><w:r><w:t w:x="a>b">hi</w:t></w:r></w:p>'; // 0.1.0 reads `b">hi`
  const commented = `<!--<w:p>${run('no')}</w:p>--><w:p>${run('hi')}</w:p>`; // 0.1.0 reads two paragraphs, now one
  for (const [label, odd] of [['another hash', gt], ['another count', commented]]) {
    const { file } = sandbox(miniDocx(`${odd}${['two', 'three'].map(ind).join('')}`));
    old.open(file, A);
    const doc = bo.open(file, A);
    const [misread, other, last] = bo.read(doc).map((p) => doc.ids.find((x) => x.id === p.chunk).id);
    const mismatch = bo.verify(file);
    assert.equal(mismatch.ok, false, label);
    const ops = [
      ...[misread, other].flatMap((chunk) => [
        { op: 'replace', chunk, text: 'new words' }, { op: 'insertAfter', chunk, text: 'new words' }, { op: 'delete', chunk }, mv('moveAfter', chunk, last),
      ]),
      [{ op: 'replace', chunk: other, text: 'new words' }, { op: 'delete', chunk: misread }],
    ];
    for (const op of ops) refused(file, () => bo.edit(doc, op, A), /^Error: this document's log was begun by an older bareoffice/);
    assert.deepEqual(bo.verify(file), mismatch, label);
  }
});
