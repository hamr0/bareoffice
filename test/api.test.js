// Public API edges: actor, macro files, size cap, store ids and hashes read back from disk, key handling.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import * as bo from '../src/index.js';
import { A, sandbox, fixture, refused, docXml, docDirOf, logPath, logLines, miniDocx } from './helpers.js';

test('actor: required, a non-empty string, and never "unknown" (that name is reserved for outside lines)', () => {
  const { file } = sandbox(fixture('fixture'));
  for (const bad of [undefined, null, '', 'unknown', 42, 'a\nb']) {
    refused(file, () => bo.open(file, { actor: /** @type {any} */ (bad) }), /actor must be/);
  }
  assert.throws(() => bo.open(file, /** @type {any} */ (undefined)), /actor must be/);
  const doc = bo.open(file, A);
  refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'x' }, { actor: 'unknown' }), /actor must be/);
  refused(file, () => bo.cite(doc, doc.ids[3].id, /** @type {any} */ ({})), /actor must be/);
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
    const c = bo.cite(doc, doc.ids[0].id, A);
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

test('history: a tampered log line cannot make it read files outside objects/ (hash shape is checked)', () => {
  const { file, home } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'one' }, A);
  const lines = logLines(file);
  lines[1].changes[0].before = 'sha256:../../../key';
  lines[1].changes[0].after = 'sha256:../../../key.pub';
  fs.writeFileSync(logPath(file), `${lines.map((l) => JSON.stringify(l)).join('\n')}\n`);
  const h = bo.history(file, doc.ids[3].id);
  assert.equal(h[0].changes[0].before_text, null);
  assert.equal(h[0].changes[0].after_text, null);
  assert.ok(fs.existsSync(path.join(home, 'key')));
  assert.equal(bo.verify(file).ok, false, 'and verify flags the edited line');
});

test('store ids: a tampered paths.json id cannot point the store at another folder', () => {
  const { file, home } = sandbox(fixture('fixture'));
  bo.open(file, A);
  const f = path.join(home, 'paths.json');
  const map = JSON.parse(fs.readFileSync(f, 'utf8'));
  map[file] = '../../..';
  fs.writeFileSync(f, JSON.stringify(map));
  assert.throws(() => bo.open(file, A), /bad document id/);
  assert.throws(() => bo.verify(file), /bad document id/);
});

test('objects are redactable: deleting one keeps the log valid and history shows null', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'secret words' }, A);
  fs.rmSync(path.join(docDirOf(file), 'objects'), { recursive: true });
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  assert.equal(bo.history(file)[1].changes[0].after_text, null);
});

test('two documents with the same name in different folders get separate logs', () => {
  const { dir, file } = sandbox(fixture('fixture'));
  const sub = path.join(dir, 'sub');
  fs.mkdirSync(sub);
  const other = path.join(sub, 'doc.docx');
  fs.copyFileSync(fixture('special'), other);
  bo.open(file, A); bo.open(other, A);
  assert.notEqual(docDirOf(file), docDirOf(other));
  assert.deepEqual(bo.verify(other), { ok: true, problems: [] });
});

test('checkCite never throws on a malformed citation', () => {
  for (const bad of [{}, { doc_root: 'x', chunk: 'p', chunk_hash: 'nope', index: 0, size: 1, proof: [] }, null, { chunk_hash: `sha256:${'0'.repeat(64)}`, index: 5, size: 2, proof: [] }]) {
    assert.equal(bo.checkCite(/** @type {any} */ (bad)), false);
  }
});

