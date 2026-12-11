// Module 0 refusal tests: every bad input must fail LOUDLY with a specific error and change nothing
// (file, log, ids.json, objects/ are compared byte for byte before and after). Also crash and key-loss behaviour.
// Needs python3 + python-docx (fixtures). No LibreOffice. Each test uses its own BAREOFFICE_HOME in a temp dir.
import { test, before } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { deflateRawSync, crc32 } from 'node:zlib';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import * as bo from './bareoffice.mjs';
import { readZip, entryData, replaceEntry } from './zip.mjs';
import { paragraphs, replaceText } from './docx.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const sha = (b) => createHash('sha256').update(b).digest('hex');
const tmp = () => fs.mkdtempSync(path.join(os.tmpdir(), 'bo-r-'));
let FX;
before(() => { FX = tmp(); execFileSync('python3', [path.join(HERE, 'make_fixtures.py'), FX]); });

/** A fresh store + a private copy of a file (or raw bytes) to work on. */
function sandbox(src) {
  const dir = tmp();
  process.env.BAREOFFICE_HOME = path.join(dir, 'store');
  const file = path.join(dir, 'doc.docx');
  if (Buffer.isBuffer(src)) fs.writeFileSync(file, src); else fs.copyFileSync(src, file);
  return { dir, file, home: process.env.BAREOFFICE_HOME };
}
const docXml = (file) => {
  const z = readZip(fs.readFileSync(file));
  return entryData(z.entries.find((e) => e.name === 'word/document.xml')).toString('utf8');
};
const logPath = (file) => {
  const home = process.env.BAREOFFICE_HOME;
  const id = JSON.parse(fs.readFileSync(path.join(home, 'paths.json'), 'utf8'))[fs.realpathSync(file)];
  return path.join(home, id, `${path.basename(fs.realpathSync(file))}.jsonl`);
};
const walk = (d, base = d) => (fs.existsSync(d) ? fs.readdirSync(d, { withFileTypes: true }).flatMap((e) => (
  e.isDirectory() ? walk(path.join(d, e.name), base) : [[path.relative(base, path.join(d, e.name)), sha(fs.readFileSync(path.join(d, e.name)))]])) : []);
/** Everything a refused call must leave alone. */
const snap = (file) => ({
  file: fs.existsSync(file) ? fs.readFileSync(file) : null,
  store: walk(process.env.BAREOFFICE_HOME),
});
/** `fn` must throw an error matching `re`, and the file, the log and the whole store must be byte-identical afterwards. */
function refused(file, fn, re) {
  const b = snap(file);
  assert.throws(fn, re);
  const a = snap(file);
  assert.deepEqual(a.file, b.file, 'the document changed after a refusal');
  assert.deepEqual(a.store, b.store, 'the store (log, ids.json, objects, paths) changed after a refusal');
}
const idOf = (doc, file, startsWith) => doc.ids[paragraphs(docXml(file)).findIndex((p) => p.text.startsWith(startsWith))].id;

// ---- hand-built zips (independent of zip.mjs, so the reader is tested against someone else's writer)
function makeZip(entries) {
  const locals = []; const centrals = []; let off = 0;
  for (const e of entries) {
    const name = Buffer.from(e.name);
    const comp = e.rawComp ?? deflateRawSync(e.data);
    const crc = e.crc ?? crc32(e.data);
    const unc = e.declUncomp ?? e.data.length;
    const l = Buffer.alloc(30); l.writeUInt32LE(0x04034b50, 0); l.writeUInt16LE(20, 4); l.writeUInt16LE(e.flags ?? 0, 6); l.writeUInt16LE(8, 8);
    l.writeUInt32LE(crc, 14); l.writeUInt32LE(comp.length, 18); l.writeUInt32LE(unc, 22); l.writeUInt16LE(name.length, 26);
    const c = Buffer.alloc(46); c.writeUInt32LE(0x02014b50, 0); c.writeUInt16LE(20, 4); c.writeUInt16LE(20, 6); c.writeUInt16LE(e.flags ?? 0, 8); c.writeUInt16LE(8, 10);
    c.writeUInt32LE(crc, 16); c.writeUInt32LE(comp.length, 20); c.writeUInt32LE(unc, 24); c.writeUInt16LE(name.length, 28); c.writeUInt32LE(off, 42);
    const local = Buffer.concat([l, name, comp]);
    locals.push(local); centrals.push(Buffer.concat([c, name])); off += local.length;
  }
  const cd = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22); eocd.writeUInt32LE(0x06054b50, 0); eocd.writeUInt16LE(entries.length, 8); eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(cd.length, 12); eocd.writeUInt32LE(off, 16);
  return Buffer.concat([...locals, cd, eocd]);
}
const bodyXml = (inner) => `<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${inner}</w:body></w:document>`;
const tinyDocx = (extra = {}) => makeZip([{ name: 'word/document.xml', data: Buffer.from(bodyXml('<w:p><w:r><w:t>hello</w:t></w:r></w:p>')), ...extra }]);
const good = () => fs.readFileSync(path.join(FX, 'fixture.docx'));
/** Patch bytes of the central record of `name` (offset inside the 46-byte record). */
function patchCentral(buf, name, at, write) {
  const e = readZip(buf).entries.find((x) => x.name === name);
  const pos = buf.indexOf(e.central);
  assert.ok(pos > 0);
  const out = Buffer.from(buf); write(out, pos + at); return out;
}

// ---------------------------------------------------------------- 4a. stale file
test('refuse: edit and cite after the file changed on disk since open', () => {
  const { file } = sandbox(path.join(FX, 'fixture.docx'));
  const doc = bo.open(file, 'agent:t');
  const z = readZip(fs.readFileSync(file));
  const xml = docXml(file).replace('Paragraph number 7', 'Paragraph number SEVEN');
  fs.writeFileSync(file, replaceEntry(z, 'word/document.xml', Buffer.from(xml)));
  refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'agent edit' }, 'agent:t'), /file changed since open/);
  refused(file, () => bo.edit(doc, { op: 'insert', after: doc.ids[3].id, text: 'agent edit' }, 'agent:t'), /file changed since open/);
  refused(file, () => bo.edit(doc, { op: 'delete', chunk: doc.ids[3].id }, 'agent:t'), /file changed since open/);
  refused(file, () => bo.cite(doc, doc.ids[3].id, 'agent:t'), /file changed since open/);
  // the way out is a fresh open: it logs the outside change, then edits work again
  const again = bo.open(file, 'agent:t');
  const lines = fs.readFileSync(logPath(file), 'utf8').trim().split('\n').map((l) => JSON.parse(l));
  assert.deepEqual(lines.map((l) => l.op), ['open', 'outside', 'open']);
  assert.equal(lines[1].changes.length, 1);
  bo.edit(again, { op: 'replace', chunk: again.ids[3].id, text: 'agent edit' }, 'agent:t');
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

// ---------------------------------------------------------------- 4b. broken zips
test('refuse: open throws on non-zip, empty, truncated and corrupted files, and writes no store', () => {
  const g = good();
  const cases = [
    ['plain text', Buffer.from('this is not a zip file at all, just text'), /not a zip/],
    ['empty file', Buffer.alloc(0), /not a zip/],
    ['truncated at half', g.subarray(0, g.length >> 1), /not a zip/],
    ['truncated inside the central directory', g.subarray(0, g.length - 40), /not a zip/],
  ];
  for (const [label, bytes, re] of cases) {
    const { file, home } = sandbox(bytes);
    assert.throws(() => bo.open(file, 'agent:t'), re, label);
    assert.equal(fs.existsSync(home), false, `${label}: a store was created`);
    assert.equal(bo.verify(file).ok, false, `${label}: verify of a file with no log must not report ok`);
  }
  // valid zip, but no word/document.xml
  let s = sandbox(makeZip([{ name: 'other.xml', data: Buffer.from('<x/>') }]));
  assert.throws(() => bo.open(s.file, 'agent:t'), /not a docx/);
  assert.equal(fs.existsSync(s.home), false);
  // crc of word/document.xml does not match its data
  const badCrc = patchCentral(g, 'word/document.xml', 16, (b, o) => b.writeUInt32LE((b.readUInt32LE(o) ^ 1) >>> 0, o));
  s = sandbox(badCrc);
  assert.throws(() => bo.open(s.file, 'agent:t'), /word\/document\.xml: crc mismatch/);
  assert.equal(fs.existsSync(s.home), false);
  // flipped byte inside the compressed stream of word/document.xml
  const z = readZip(g); const e = z.entries.find((x) => x.name === 'word/document.xml');
  const dataAt = g.indexOf(e.local) + 30 + e.local.readUInt16LE(26) + e.local.readUInt16LE(28);
  for (let k = 0; k < 10; k += 1) { // a flip may break the zlib stream or only the data: either way something must refuse
    const b = Buffer.from(g); b[dataAt + 5 + k * 7] ^= 0xff;
    s = sandbox(b);
    assert.throws(() => bo.open(s.file, 'agent:t'), /crc mismatch|size mismatch|invalid|incorrect|unexpected/i, `flip ${k}`);
    assert.equal(fs.existsSync(s.home), false);
  }
});

test('refuse: a file damaged AFTER a good open: open throws, verify reports, log untouched', () => {
  const { file } = sandbox(path.join(FX, 'fixture.docx'));
  bo.open(file, 'agent:t');
  const good0 = fs.readFileSync(file);
  for (const [label, bytes, re] of [
    ['truncated', good0.subarray(0, good0.length >> 1), /not a zip/],
    ['not a zip', Buffer.from('overwritten'), /not a zip/],
  ]) {
    fs.writeFileSync(file, bytes);
    refused(file, () => bo.open(file, 'agent:t'), re);
    const v = bo.verify(file);
    assert.equal(v.ok, false, label);
    assert.ok(v.problems.some((p) => /file on disk differs/.test(p)), `${label}: ${v.problems}`);
    assert.ok(v.problems.some((p) => /file unreadable/.test(p)), `${label}: ${v.problems}`);
  }
  fs.writeFileSync(file, good0);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] }, 'restoring the file restores a clean verify');
});

// ---------------------------------------------------------------- 4c. zip bombs
test('refuse: zip bomb, honest declared size over the cap', () => {
  const { file, home } = sandbox(tinyDocx({ data: Buffer.alloc(70 * 1024 * 1024, 0x20) }));
  assert.ok(fs.statSync(file).size < 200 * 1024, 'the bomb itself must be small');
  assert.throws(() => bo.open(file, 'agent:t'), /word\/document\.xml too large/);
  assert.equal(fs.existsSync(home), false);
});

test('refuse: zip bomb, declared size lies small (real inflated size over the cap)', () => {
  const { file, home } = sandbox(tinyDocx({ data: Buffer.alloc(70 * 1024 * 1024, 0x20), declUncomp: 100 }));
  assert.ok(fs.statSync(file).size < 200 * 1024);
  const before = process.memoryUsage().rss;
  assert.throws(() => bo.open(file, 'agent:t'), (e) => e.code === 'ERR_BUFFER_TOO_LARGE');
  assert.ok(process.memoryUsage().rss - before < 200 * 1024 * 1024, 'the bomb was inflated in full');
  assert.equal(fs.existsSync(home), false);
});

test('refuse: declared size lies small but real size is under the cap (size mismatch)', () => {
  const { file, home } = sandbox(tinyDocx({ data: Buffer.from(bodyXml('<w:p><w:r><w:t>hello</w:t></w:r></w:p>')), declUncomp: 10 }));
  assert.throws(() => bo.open(file, 'agent:t'), /size mismatch/);
  assert.equal(fs.existsSync(home), false);
});

test('verify on a bomb that replaced a good file reports, never throws or inflates', () => {
  const { file } = sandbox(path.join(FX, 'fixture.docx'));
  bo.open(file, 'agent:t');
  fs.writeFileSync(file, tinyDocx({ data: Buffer.alloc(70 * 1024 * 1024, 0x20), declUncomp: 100 }));
  const v = bo.verify(file);
  assert.equal(v.ok, false);
  assert.ok(v.problems.some((p) => /file unreadable/.test(p)));
});

// ---------------------------------------------------------------- 4d. encrypted, zip64
test('refuse: encrypted entry flag (on any entry, even one we never edit)', () => {
  const g = good();
  for (const name of ['word/document.xml', readZip(g).entries.find((e) => e.name !== 'word/document.xml').name]) {
    const enc = patchCentral(g, name, 8, (b, o) => b.writeUInt16LE(b.readUInt16LE(o) | 1, o));
    const { file, home } = sandbox(enc);
    assert.throws(() => bo.open(file, 'agent:t'), new RegExp(`encrypted entry: ${name.replace(/[.\\/\[\]]/g, '\\$&')}`));
    assert.equal(fs.existsSync(home), false);
  }
});

test('refuse: zip64 markers (end record, and per-entry sizes/offset)', () => {
  const g = good();
  const eocd = g.length - 22; // the fixture has no zip comment
  assert.equal(g.readUInt32LE(eocd), 0x06054b50);
  const cases = {
    'entry count 0xffff': (b) => b.writeUInt16LE(0xffff, eocd + 10),
    'directory offset 0xffffffff': (b) => b.writeUInt32LE(0xffffffff, eocd + 16),
  };
  for (const [label, f] of Object.entries(cases)) {
    const b = Buffer.from(g); f(b);
    const { file, home } = sandbox(b);
    assert.throws(() => bo.open(file, 'agent:t'), /zip64 not supported/, label);
    assert.equal(fs.existsSync(home), false);
  }
  for (const [label, at] of [['compressed size', 20], ['uncompressed size', 24], ['local offset', 42]]) {
    const b = patchCentral(g, 'word/document.xml', at, (x, o) => x.writeUInt32LE(0xffffffff, o));
    const { file, home } = sandbox(b);
    assert.throws(() => bo.open(file, 'agent:t'), /zip64 not supported/, label);
    assert.equal(fs.existsSync(home), false);
  }
});

// ---------------------------------------------------------------- 4e. paragraph edits that must be refused
test('refuse: text box host, tabs-only paragraph, tab/newline in new text; and the allowed neighbours still work', () => {
  const { file } = sandbox(path.join(FX, 'special.docx'));
  const doc = bo.open(file, 'agent:t');
  const host = idOf(doc, file, 'Textbox host');
  const tabsOnly = doc.ids[paragraphs(docXml(file)).findIndex((p) => p.text === '\t')].id;
  const intro = idOf(doc, file, 'Intro');
  const rep = (chunk, text) => () => bo.edit(doc, { op: 'replace', chunk, text }, 'agent:t');
  // nested text box
  refused(file, rep(host, 'Replacement for the host.'), /paragraph holds a text box: edit refused/);
  refused(file, () => bo.edit(doc, { op: 'delete', chunk: host }, 'agent:t'), /edit would not apply cleanly: refused/);
  // tabs-only paragraph (regression for the earlier bug): both ways in are refused
  refused(file, rep(tabsOnly, 'abc'), /edit removes a tab or line break/);
  refused(file, rep(tabsOnly, '\tabc'), /paragraph holds only tabs or line breaks: edit refused/);
  refused(file, rep(tabsOnly, 'abc\t'), /paragraph holds only tabs or line breaks: edit refused/);
  refused(file, rep(tabsOnly, '\t'), /edit changes nothing/);
  // new text may not carry a tab or newline
  refused(file, rep(intro, 'Intro\twith a tab'), /new text adds a tab or line break/);
  refused(file, rep(intro, 'Intro\nwith a newline'), /new text adds a tab or line break/);
  refused(file, rep(intro, 'Intro\r\nwith crlf'), /new text adds a tab or line break/);
  refused(file, () => bo.edit(doc, { op: 'insert', after: intro, text: 'a\tb' }, 'agent:t'), /tabs and line breaks: not in v1/);
  refused(file, () => bo.edit(doc, { op: 'insert', before: intro, text: 'a\nb' }, 'agent:t'), /tabs and line breaks: not in v1/);
  // an edit that would delete a tab inside a tab-separated paragraph
  const row = idOf(doc, file, 'Name\tValue');
  refused(file, rep(row, 'NameValue\tNote'), /edit removes a tab or line break/);
  // allowed neighbours: a word change that keeps the tabs, and an edit inside the text box's own paragraph
  bo.edit(doc, { op: 'replace', chunk: row, text: 'Name\tVal\tNote' }, 'agent:t');
  assert.equal(paragraphs(docXml(file)).find((p) => p.text.startsWith('Name')).text, 'Name\tVal\tNote');
  bo.edit(doc, { op: 'replace', chunk: idOf(doc, file, 'inner box'), text: 'inner box EDITED' }, 'agent:t');
  assert.ok(paragraphs(docXml(file)).some((p) => p.text === 'inner box EDITED'));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

// ---------------------------------------------------------------- 4f. deletes that must be refused
test('refuse: delete of a section-break paragraph and of the last paragraph in a table cell', () => {
  const { file } = sandbox(path.join(FX, 'special.docx'));
  const doc = bo.open(file, 'agent:t');
  const ps = paragraphs(docXml(file));
  const xml = docXml(file);
  const sect = ps.findIndex((p) => /<w:sectPr/.test(xml.slice(p.start, p.end)));
  assert.ok(sect >= 0, 'fixture has no paragraph with a section break');
  const del = (i) => () => bo.edit(doc, { op: 'delete', chunk: doc.ids[i].id }, 'agent:t');
  refused(file, del(sect), /paragraph holds a section break: delete refused/);
  const only = ps.findIndex((p) => p.text === 'only paragraph in this cell');
  refused(file, del(only), /last paragraph in a table cell: delete refused/);
  // a cell with two paragraphs: the first may go; then the survivor is the last one and is refused
  const second = ps.findIndex((p) => p.text === 'second paragraph of two');
  const first = ps.findIndex((p) => p.text === 'first paragraph of two');
  bo.edit(doc, { op: 'delete', chunk: doc.ids[second].id }, 'agent:t');
  refused(file, del(first), /last paragraph in a table cell: delete refused/);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

// ---------------------------------------------------------------- 4g. unknown chunk ids
test('refuse: unknown chunk id in edit and cite, unknown op, no-op edit', () => {
  const { file } = sandbox(path.join(FX, 'fixture.docx'));
  const doc = bo.open(file, 'agent:t');
  const real = doc.ids[4];
  for (const bad of ['pdeadbeef', '', undefined, 'p:5']) {
    refused(file, () => bo.edit(doc, { op: 'replace', chunk: bad, text: 'x' }, 'agent:t'), /no such chunk/);
    refused(file, () => bo.edit(doc, { op: 'delete', chunk: bad }, 'agent:t'), /no such chunk/);
    refused(file, () => bo.edit(doc, { op: 'insert', after: bad, text: 'x' }, 'agent:t'), /no such chunk/);
    refused(file, () => bo.edit(doc, { op: 'insert', before: bad, text: 'x' }, 'agent:t'), /no such chunk/);
    refused(file, () => bo.cite(doc, bad, 'agent:t'), /no such chunk/);
  }
  refused(file, () => bo.edit(doc, { op: 'move', chunk: real.id }, 'agent:t'), /unknown op: move/);
  refused(file, () => bo.edit(doc, { op: 'replace', chunk: real.id, text: paragraphs(docXml(file))[4].text }, 'agent:t'), /edit changes nothing/);
});

// ---------------------------------------------------------------- 4h. signing key lost
test('key deleted after first use: open and edit refuse (no new key minted), verify reports every line', () => {
  const { file, home } = sandbox(path.join(FX, 'fixture.docx'));
  const doc = bo.open(file, 'agent:t');
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'one' }, 'agent:t');
  const n = fs.readFileSync(logPath(file), 'utf8').trim().split('\n').length;
  fs.rmSync(path.join(home, 'key'));
  // verify needs only the public key: with it, the log still verifies
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  const open = () => bo.open(file, 'agent:t');
  refused(file, open, /signing key missing from an existing store/);
  refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[4].id, text: 'two' }, 'agent:t'), /signing key missing from an existing store/);
  refused(file, () => bo.cite(doc, doc.ids[4].id, 'agent:t'), /signing key missing from an existing store/);
  assert.equal(fs.existsSync(path.join(home, 'key')), false, 'a new private key was minted');
  // a brand-new doc in the same store is refused too, with nothing written for it
  const other = path.join(path.dirname(file), 'other.docx');
  fs.copyFileSync(path.join(FX, 'fixture.docx'), other);
  refused(other, () => bo.open(other, 'agent:t'), /signing key missing from an existing store/);
  // both key files gone: verify must not pass quietly, it flags the key and every line
  fs.rmSync(path.join(home, 'key.pub'));
  const v = bo.verify(file);
  assert.equal(v.ok, false);
  assert.ok(v.problems.includes('key.pub missing'));
  assert.equal(v.problems.filter((p) => /bad signature/.test(p)).length, n, 'every line must be flagged');
});

// ---------------------------------------------------------------- 5. crash between file write and log append
const skipRoot = process.getuid?.() === 0 ? { skip: 'root ignores file modes' } : {};

test('crash A: log append fails after the file and ids.json were written (log read-only)', skipRoot, () => {
  const { file } = sandbox(path.join(FX, 'fixture.docx'));
  const doc = bo.open(file, 'agent:t');
  const lp = logPath(file);
  const logBefore = fs.readFileSync(lp);
  const text = 'text written by the crashed edit';
  fs.chmodSync(lp, 0o444);
  assert.throws(() => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text }, 'agent:t'), /EACCES/);
  fs.chmodSync(lp, 0o644);
  assert.deepEqual(fs.readFileSync(lp), logBefore, 'the log must not have grown');
  // What is left behind: the file HAS the change, ids.json has it, the log does not. Never silent:
  assert.ok(paragraphs(docXml(file)).some((p) => p.text === text), 'the file holds the edit');
  assert.ok(fs.existsSync(path.join(path.dirname(lp), 'objects', sha(text))), 'the new text is kept in objects/');
  const v = bo.verify(file);
  assert.equal(v.ok, false, 'verify must flag the unlogged edit');
  assert.ok(v.problems.some((p) => /file on disk differs from last logged state/.test(p)), v.problems.join('|'));
  assert.ok(v.problems.some((p) => /ids\.json root differs/.test(p)), v.problems.join('|'));
  assert.equal(bo.history(file).some((e) => e.op === 'replace'), false, 'history shows no edit: the log never got it');
  // PINNED CURRENT BEHAVIOUR (a gap, reported in the PRD): the next open does NOT log it as `outside`; it refuses.
  // The doc is stuck until an operator repairs it. The edit is detectable, not recoverable by the tool.
  refused(file, () => bo.open(file, 'agent:t'), /ids\.json does not match the log: run verify/);
  assert.equal(bo.verify(file).ok, false, 'still flagged after the refused open');
});

test('crash B: ids.json write fails after the file was written (store dir read-only)', skipRoot, () => {
  const { file } = sandbox(path.join(FX, 'fixture.docx'));
  const doc = bo.open(file, 'agent:t');
  const lp = logPath(file);
  const dir = path.dirname(lp);
  const logBefore = fs.readFileSync(lp);
  const text = 'text written by the second crashed edit';
  const before = doc.ids.map((x) => x.id);
  fs.chmodSync(dir, 0o555);
  try { assert.throws(() => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text }, 'agent:t'), /EACCES/); } finally { fs.chmodSync(dir, 0o755); }
  assert.deepEqual(fs.readFileSync(lp), logBefore);
  assert.ok(paragraphs(docXml(file)).some((p) => p.text === text), 'the file holds the edit');
  const v = bo.verify(file);
  assert.equal(v.ok, false);
  assert.ok(v.problems.some((p) => /file on disk differs/.test(p)), v.problems.join('|'));
  // the stale handle is refused (the file moved under it)
  refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[4].id, text: 'x' }, 'agent:t'), /file changed since open/);
  // PINNED: this crash point self-heals. The next open logs the edit as an `outside` change (actor unknown), nothing is lost.
  const again = bo.open(file, 'agent:t');
  const lines = fs.readFileSync(lp, 'utf8').trim().split('\n').map((l) => JSON.parse(l));
  const out = lines.find((l) => l.op === 'outside');
  assert.ok(out, 'no outside line');
  assert.equal(out.actor, 'unknown');
  assert.equal(out.changes.length, 1);
  assert.equal(out.changes[0].chunk, before[3]);
  assert.equal(out.changes[0].after, `sha256:${sha(text)}`);
  assert.deepEqual(again.ids.map((x) => x.id), before, 'IDs unchanged');
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

// ---------------------------------------------------------------- 6. self-closed <w:t />
test('docx: spaced self-closed <w:t /> does not swallow neighbouring text', () => {
  for (const empty of ['<w:t />', '<w:t/>', '<w:t xml:space="preserve" />', '<w:t  />']) {
    const xml = bodyXml(`<w:p><w:r>${empty}</w:r><w:r><w:t>abc</w:t></w:r></w:p><w:p><w:r>${empty}<w:t>second</w:t></w:r></w:p><w:p><w:r>${empty}</w:r></w:p>`);
    const ps = paragraphs(xml);
    assert.deepEqual(ps.map((p) => p.text), ['abc', 'second', ''], empty);
    const out = replaceText(xml, ps[0], 'abX');
    assert.deepEqual(paragraphs(out).map((p) => p.text), ['abX', 'second', ''], empty);
    assert.ok(out.includes(empty), `${empty} was lost`);
    assert.deepEqual(paragraphs(replaceText(out, paragraphs(out)[2], 'filled')).map((p) => p.text), ['abX', 'second', 'filled'], empty);
  }
  // normal tags with attributes still parse
  assert.equal(paragraphs(bodyXml('<w:p><w:r><w:t xml:space="preserve"> a </w:t></w:r></w:p>'))[0].text, ' a ');
});
