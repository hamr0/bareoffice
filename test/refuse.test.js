// Module 0 refusal tests: every bad input must fail LOUDLY with a specific error and change nothing
// (file, ledger, key are compared byte for byte before and after). Also key loss.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import * as bo from '../src/index.js';
import { readZip, replaceEntry } from '../src/zip.js';
import * as docx from '../src/docx.js';
import {
  A, FC, T, sha, sandbox, docXml, logPath, logLines, fixture, refused, idOf, makeZip, bodyXml, miniDocx, good, patchCentral, texts,
} from './helpers.js';
const { paragraphs, replaceText, loadDocx, insertAfter } = docx;
const soundTags = (xml) => docx.soundTags(xml); // looked up per call, so one missing export fails only its own tests
const tinyDocx = (extra = {}) => miniDocx('<w:p><w:r><w:t>hello</w:t></w:r></w:p>', extra);

// ---------------------------------------------------------------- 4a. stale file
test('refuse: edit and cite after the file changed on disk since open', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const z = readZip(fs.readFileSync(file));
  const xml = docXml(file).replace('Paragraph number 7', 'Paragraph number SEVEN');
  fs.writeFileSync(file, replaceEntry(z, 'word/document.xml', Buffer.from(xml)));
  refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'agent edit' }, A), /file changed since open/);
  refused(file, () => bo.edit(doc, { op: 'insertAfter', chunk: doc.ids[3].id, text: 'agent edit' }, A), /file changed since open/);
  refused(file, () => bo.edit(doc, { op: 'delete', chunk: doc.ids[3].id }, A), /file changed since open/);
  refused(file, () => bo.cite(doc, doc.ids[3].id, 'Paragraph', A), /file changed since open/);
  // the way out is a fresh open: it logs the outside change, then edits work again
  const again = bo.open(file, A);
  const lines = logLines(file);
  assert.deepEqual(lines.map((l) => l.op), ['open', 'outside', 'open']);
  assert.equal(lines[1].changes.length, 1);
  bo.edit(again, { op: 'replace', chunk: again.ids[3].id, text: 'agent edit' }, A);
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
    assert.throws(() => bo.open(file, A), re, label);
    assert.equal(fs.existsSync(home), false, `${label}: a store was created`);
    assert.equal(bo.verify(file).ok, false, `${label}: verify of a file with no log must not report ok`);
  }
  // valid zip, but no word/document.xml
  let s = sandbox(makeZip([{ name: 'other.xml', data: Buffer.from('<x/>') }]));
  assert.throws(() => bo.open(s.file, A), /not a docx/);
  assert.equal(fs.existsSync(s.home), false);
  // crc of word/document.xml does not match its data
  const badCrc = patchCentral(g, 'word/document.xml', 16, (b, o) => b.writeUInt32LE((b.readUInt32LE(o) ^ 1) >>> 0, o));
  s = sandbox(badCrc);
  assert.throws(() => bo.open(s.file, A), /word\/document\.xml: crc mismatch/);
  assert.equal(fs.existsSync(s.home), false);
  // flipped byte inside the compressed stream of word/document.xml
  const z = readZip(g); const e = z.entries.find((x) => x.name === 'word/document.xml');
  const dataAt = g.indexOf(e.local) + 30 + e.local.readUInt16LE(26) + e.local.readUInt16LE(28);
  for (let k = 0; k < 10; k += 1) { // a flip may break the zlib stream or only the data: either way something must refuse
    const b = Buffer.from(g); b[dataAt + 5 + k * 7] ^= 0xff;
    s = sandbox(b);
    assert.throws(() => bo.open(s.file, A), /crc mismatch|size mismatch|invalid|incorrect|unexpected/i, `flip ${k}`);
    assert.equal(fs.existsSync(s.home), false);
  }
});

test('refuse: a file damaged AFTER a good open: open throws, verify reports, log untouched', () => {
  const { file } = sandbox(fixture('fixture'));
  bo.open(file, A);
  const good0 = fs.readFileSync(file);
  for (const [label, bytes, re] of [
    ['truncated', good0.subarray(0, good0.length >> 1), /not a zip/],
    ['not a zip', Buffer.from('overwritten'), /not a zip/],
  ]) {
    fs.writeFileSync(file, bytes);
    refused(file, () => bo.open(file, A), re);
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
  assert.throws(() => bo.open(file, A), /word\/document\.xml too large/);
  assert.equal(fs.existsSync(home), false);
});

test('refuse: zip bomb, declared size lies small (real inflated size over the cap)', () => {
  const { file, home } = sandbox(tinyDocx({ data: Buffer.alloc(70 * 1024 * 1024, 0x20), declUncomp: 100 }));
  assert.ok(fs.statSync(file).size < 200 * 1024);
  const before = process.memoryUsage().rss;
  assert.throws(() => bo.open(file, A), (e) => e.code === 'ERR_BUFFER_TOO_LARGE');
  assert.ok(process.memoryUsage().rss - before < 200 * 1024 * 1024, 'the bomb was inflated in full');
  assert.equal(fs.existsSync(home), false);
});

test('refuse: declared size lies small but real size is under the cap (size mismatch)', () => {
  const { file, home } = sandbox(tinyDocx({ data: Buffer.from(bodyXml('<w:p><w:r><w:t>hello</w:t></w:r></w:p>')), declUncomp: 10 }));
  assert.throws(() => bo.open(file, A), /size mismatch/);
  assert.equal(fs.existsSync(home), false);
});

test('verify on a bomb that replaced a good file reports, never throws or inflates', () => {
  const { file } = sandbox(fixture('fixture'));
  bo.open(file, A);
  fs.writeFileSync(file, tinyDocx({ data: Buffer.alloc(70 * 1024 * 1024, 0x20), declUncomp: 100 }));
  const v = bo.verify(file);
  assert.equal(v.ok, false);
  assert.ok(v.problems.some((p) => /file unreadable/.test(p)));
});

// ---------------------------------------------------------------- 4c2. hostile xml: each paragraph reads only its own bytes
// Measured at n = 32000: the old scan took 4.9 s to 146 s per shape (4x per doubling), the fix 2 to 600 ms (2x per doubling).
// The budget sits between the two, so a slow machine passes and a return to a quadratic scan does not.
// It is CPU time of this process (user + system, GC and JIT threads included), not wall time: other processes taking
// the cores stretch the wall clock several times over, and CPU time far less.
const N = 32000;
const BUDGET_MS = 2000;
const rep = (s, n) => s.repeat(n);
/** Run `fn` and return the CPU time it cost, in ms. */
const cpuMs = (fn) => {
  const t0 = process.cpuUsage();
  fn();
  const { user, system } = process.cpuUsage(t0);
  return (user + system) / 1000;
};
const HOSTILE = {
  'wide paragraph (one paragraph, many children)': '<w:p>' + rep('<w:p><w:r><w:t>a</w:t></w:r></w:p>', N) + '</w:p>',
  'deep paragraphs (nested n levels)': rep('<w:p><w:r><w:t>a</w:t></w:r>', N) + rep('</w:p>', N),
  'unclosed <w:pPr>': rep('<w:p><w:pPr><w:r><w:t>a</w:t></w:r>', N) + rep('</w:p>', N),
  'paragraphs and cells nested alternately': rep('<w:p><w:tc>', N / 2) + rep('<w:t>a</w:t>', 4) + rep('</w:tc></w:p>', N / 2),
  'self-closed <w:t /> tags that cannot be told from open ones': '<w:p>' + rep('<w:t ', N) + '/></w:p>',
  // N / 2 levels of two paragraphs each. Smaller lets a quadratic twin marking pass when run without coverage.
  'nested twin AlternateContents': rep('<mc:AlternateContent><mc:Choice><w:p/></mc:Choice><mc:Fallback><w:p/>', N / 2) + rep('</mc:Fallback></mc:AlternateContent>', N / 2),
  'many AlternateContents with text in one paragraph': '<w:p>' + rep('<mc:AlternateContent><mc:Choice><w:t>a</w:t></mc:Choice></mc:AlternateContent>', N) + '</w:p>',
  'AlternateContents nested inside one paragraph': '<w:p>' + rep('<mc:AlternateContent><mc:Choice>', N) + '<w:t>a</w:t>' + rep('</mc:Choice></mc:AlternateContent>', N) + '</w:p>',
  'many unclosed <w:noBreakHyphen with one >': '<w:p>' + rep('<w:noBreakHyphen ', N) + '/></w:p>',
  'unclosed mc tags with no closing >': '<w:p>' + rep('<mc:AlternateContent ', N) + rep('<mc:Choice ', N) + '</w:p>',
  'many unclosed <w:tab before one >': '<w:p>' + rep('<w:tab ', N) + '></w:p>',
  'many unclosed <w:br before one >': '<w:p>' + rep('<w:br ', N) + '></w:p>',
  'many unclosed <w:cr before one >': '<w:p>' + rep('<w:cr ', N) + '></w:p>',
  'comments with no end in a paragraph': '<w:p>' + rep('<!--', N) + '</w:p>',
  'CDATA with no end in a paragraph': '<w:p>' + rep('<![CDATA[', N) + '</w:p>',
  'instructions with no end in a paragraph': '<w:p>' + rep('<?', N) + '</w:p>',
  'attribute values with no end in a paragraph': '<w:p>' + rep('<a x="', N) + '</w:p>',
};
for (const [name, inner] of Object.entries(HOSTILE)) {
  test(`refuse: hostile xml, ${name}, is read in linear time`, () => {
    const buf = miniDocx(inner);
    const ms = cpuMs(() => {
      try { loadDocx(buf); } catch { /* a refusal is fine; a long wait is not */ }
    });
    assert.ok(ms < BUDGET_MS, `${name}: ${Math.round(ms)} ms for n=${N}`);
  });
}

test('refuse: hostile xml, a truncated document of paragraph tags with no closing >, is read in linear time', () => {
  const xml = rep('<w:p ', N); // a real docx ends in </w:document>, so this needs the bare xml
  const ms = cpuMs(() => paragraphs(xml));
  assert.ok(ms < BUDGET_MS, `${Math.round(ms)} ms for n=${N}`);
});

test('refuse: an unclosed <w:t> is refused, and a hostile pile of them is refused fast', () => {
  const one = sandbox(miniDocx('<w:p><w:r><w:t>kept</w:r></w:p><w:p><w:r><w:t>next</w:t></w:r></w:p>'));
  refused(one.file, () => bo.open(one.file, A), /unclosed <w:t>/);
  assert.equal(fs.existsSync(one.home), false);
  // a `</w:t>` later in the same paragraph is the old reading: the text runs up to it
  assert.equal(paragraphs(bodyXml('<w:p><w:t>a<w:b/>b</w:t></w:p>'))[0].text, 'a<w:b/>b');
  const buf = miniDocx(rep('<w:p><w:r><w:t>x</w:r></w:p>', N) + '<w:p><w:r><w:t>y</w:t></w:r></w:p>');
  const ms = cpuMs(() => assert.throws(() => loadDocx(buf), /unclosed <w:t>/));
  assert.ok(ms < BUDGET_MS, `${Math.round(ms)} ms for n=${N}`);
});

test('refuse: a character reference beyond Unicode is a bad file, said plainly', () => {
  for (const ref of ['&#x110000;', '&#1114112;', `&#${'9'.repeat(400)};`]) {
    const { file, home } = sandbox(miniDocx(`<w:p>${T(`a${ref}b`)}</w:p>`));
    refused(file, () => bo.open(file, A), /^Error: bad character reference in word\/document\.xml$/);
    assert.equal(fs.existsSync(home), false, 'a store was created');
  }
  assert.equal(paragraphs(bodyXml(`<w:p>${T('a&#x10FFFF;b')}</w:p>`))[0].text, 'a\u{10FFFF}b', 'the last code point is still read');
});

// ---------------------------------------------------------------- 4d. encrypted, zip64
test('refuse: encrypted entry flag (on any entry, even one we never edit)', () => {
  const g = good();
  for (const name of ['word/document.xml', readZip(g).entries.find((e) => e.name !== 'word/document.xml').name]) {
    const enc = patchCentral(g, name, 8, (b, o) => b.writeUInt16LE(b.readUInt16LE(o) | 1, o));
    const { file, home } = sandbox(enc);
    assert.throws(() => bo.open(file, A), new RegExp(`encrypted entry: ${name.replace(/[.\\/\[\]]/g, '\\$&')}`));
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
    assert.throws(() => bo.open(file, A), /zip64 not supported/, label);
    assert.equal(fs.existsSync(home), false);
  }
  for (const [label, at] of [['compressed size', 20], ['uncompressed size', 24], ['local offset', 42]]) {
    const b = patchCentral(g, 'word/document.xml', at, (x, o) => x.writeUInt32LE(0xffffffff, o));
    const { file, home } = sandbox(b);
    assert.throws(() => bo.open(file, A), /zip64 not supported/, label);
    assert.equal(fs.existsSync(home), false);
  }
});

// ---------------------------------------------------------------- 4e. paragraph edits that must be refused
test('refuse: text box host, tabs-only paragraph, newline in new text; and the allowed neighbours still work', () => {
  const { file } = sandbox(fixture('special'));
  const doc = bo.open(file, A);
  const host = idOf(doc, file, 'Textbox host');
  const tabsOnly = doc.ids[paragraphs(docXml(file)).findIndex((p) => p.text === '\t')].id;
  const intro = idOf(doc, file, 'Intro');
  const rep = (chunk, text) => () => bo.edit(doc, { op: 'replace', chunk, text }, A);
  // nested text box
  refused(file, rep(host, 'Replacement for the host.'), /paragraph holds a text box: edit refused/);
  refused(file, () => bo.edit(doc, { op: 'delete', chunk: host }, A), /edit would not apply cleanly: refused/);
  // tabs-only paragraph (regression for the earlier bug): the tab cannot go; words may be written beside it
  refused(file, rep(tabsOnly, 'abc'), /edit removes a tab \(the paragraph has 1, the new text 0\)/);
  refused(file, rep(tabsOnly, '\t'), /edit changes nothing/);
  rep(tabsOnly, '\tabc')();
  rep(tabsOnly, 'xyz\tabc')();
  assert.ok(paragraphs(docXml(file)).some((p) => p.text === 'xyz\tabc'));
  // new text may not carry a newline (a tab it may: test/docx.test.js)
  refused(file, rep(intro, 'Intro\nwith a newline'), /new text has a line break: not in v1/);
  refused(file, rep(intro, 'Intro\r\nwith crlf'), /new text has a line break/);
  refused(file, () => bo.edit(doc, { op: 'insertBefore', chunk: intro, text: 'a\nb' }, A), /new text has a line break/);
  // an edit that would delete a tab inside a tab-separated paragraph
  const row = idOf(doc, file, 'Name\tValue');
  refused(file, rep(row, 'NameValue\tNote'), /edit removes a tab \(the paragraph has 2, the new text 1\)/);
  // allowed neighbours: a word change that keeps the tabs, and an edit inside the text box's own paragraph
  bo.edit(doc, { op: 'replace', chunk: row, text: 'Name\tVal\tNote' }, A);
  assert.equal(paragraphs(docXml(file)).find((p) => p.text.startsWith('Name')).text, 'Name\tVal\tNote');
  bo.edit(doc, { op: 'replace', chunk: idOf(doc, file, 'inner box'), text: 'inner box EDITED' }, A);
  assert.ok(paragraphs(docXml(file)).some((p) => p.text === 'inner box EDITED'));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

// ---------------------------------------------------------------- 4f. deletes that must be refused
test('refuse: delete of a section-break paragraph and of the last paragraph in a table cell', () => {
  const { file } = sandbox(fixture('special'));
  const doc = bo.open(file, A);
  const ps = paragraphs(docXml(file));
  const xml = docXml(file);
  const sect = ps.findIndex((p) => /<w:sectPr/.test(xml.slice(p.start, p.end)));
  assert.ok(sect >= 0, 'fixture has no paragraph with a section break');
  const del = (i) => () => bo.edit(doc, { op: 'delete', chunk: doc.ids[i].id }, A);
  refused(file, del(sect), /paragraph holds a section break: delete refused/);
  const only = ps.findIndex((p) => p.text === 'only paragraph in this cell');
  refused(file, del(only), /last paragraph in a table cell: delete refused/);
  // a cell with two paragraphs: the first may go; then the survivor is the last one and is refused
  const second = ps.findIndex((p) => p.text === 'second paragraph of two');
  const first = ps.findIndex((p) => p.text === 'first paragraph of two');
  bo.edit(doc, { op: 'delete', chunk: doc.ids[second].id }, A);
  refused(file, del(first), /last paragraph in a table cell: delete refused/);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

// ---------------------------------------------------------------- 4g. unknown chunk ids
test('refuse: unknown chunk id in edit and cite, unknown op, no-op edit', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const real = doc.ids[4];
  for (const bad of ['pdeadbeef', '', undefined, 'p:5']) {
    refused(file, () => bo.edit(doc, { op: 'replace', chunk: bad, text: 'x' }, A), /no such chunk/);
    refused(file, () => bo.edit(doc, { op: 'delete', chunk: bad }, A), /no such chunk/);
    refused(file, () => bo.edit(doc, { op: 'insertAfter', chunk: bad, text: 'x' }, A), /no such chunk/);
    refused(file, () => bo.edit(doc, { op: 'insertBefore', chunk: bad, text: 'x' }, A), /no such chunk/);
    refused(file, () => bo.cite(doc, bad, 'Paragraph', A), /no such chunk/);
  }
  refused(file, () => bo.edit(doc, { op: 'move', chunk: real.id }, A), /unknown op: move/);
  refused(file, () => bo.edit(doc, { op: 'replace', chunk: real.id, text: paragraphs(docXml(file))[4].text }, A), /edit changes nothing/);
});

// ---------------------------------------------------------------- 4h. signing key lost
test('key deleted after first use: open and edit refuse (no new key minted), verify reports every line', () => {
  const { file, home } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'one' }, A);
  const n = fs.readFileSync(logPath(file), 'utf8').trim().split('\n').length;
  fs.rmSync(path.join(home, 'key'));
  // verify needs only the public key: with it, the log still verifies
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  const open = () => bo.open(file, A);
  refused(file, open, /signing key missing from an existing store/);
  refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[4].id, text: 'two' }, A), /signing key missing from an existing store/);
  refused(file, () => bo.cite(doc, doc.ids[4].id, 'Paragraph', A), /signing key missing from an existing store/);
  assert.equal(fs.existsSync(path.join(home, 'key')), false, 'a new private key was minted');
  // a brand-new doc in the same store is refused too, with nothing written for it
  const other = path.join(path.dirname(file), 'other.docx');
  fs.copyFileSync(fixture('fixture'), other);
  refused(other, () => bo.open(other, A), /signing key missing from an existing store/);
  // both key files gone: verify must not pass quietly, it flags the key and every line
  fs.rmSync(path.join(home, 'key.pub'));
  const v = bo.verify(file);
  assert.equal(v.ok, false);
  assert.ok(v.problems.includes('key.pub missing'));
  assert.equal(v.problems.filter((p) => /bad signature/.test(p)).length, n, 'every line must be flagged');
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

test('refuse: delete of the only paragraph in a text box, file and ledger unchanged; one of two still deletes', () => {
  const { file } = sandbox(fixture('special'));
  const doc = bo.open(file, A);
  const only = idOf(doc, file, 'inner box');
  refused(file, () => bo.edit(doc, { op: 'delete', chunk: only }, A), /last paragraph in a text box: delete refused/);
  bo.edit(doc, { op: 'insertAfter', chunk: only, text: 'second in the box' }, A);
  bo.edit(doc, { op: 'delete', chunk: only }, A);
  assert.ok(paragraphs(docXml(file)).some((p) => p.text === 'second in the box'));
  refused(file, () => bo.edit(doc, { op: 'delete', chunk: idOf(doc, file, 'second in the box') }, A), /last paragraph in a text box: delete refused/);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

// ---------------------------------------------------------------- 8. the tag safety net (D31)
test('tags inside comments are not tags: the paragraph is read right, and deleting it removes exactly it', () => {
  const next = '<w:p><w:r><w:t>b</w:t></w:r></w:p>';
  const { file } = sandbox(miniDocx(`<w:p><!-- </w:p> --><w:r><w:t>a</w:t></w:r><!-- <w:p> --></w:p>${next}`));
  const doc = bo.open(file, A);
  assert.deepEqual(doc.ids.map((x) => x.h), [sha('a'), sha('b')]);
  bo.edit(doc, { op: 'delete', chunk: doc.ids[0].id }, A);
  assert.equal(docXml(file), bodyXml(next));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

const FOUR_OPS = [{ op: 'replace', text: 'x' }, { op: 'insertAfter', text: 'x' }, { op: 'insertBefore', text: 'x' }, { op: 'delete' }];
const ALREADY_BROKEN = {
  'unbalanced tags': '<w:p><w:r><w:t>a</w:t></w:p><w:p><w:r><w:t>b</w:t></w:r></w:p>',
  'an attribute written twice, beside the edited paragraph': '<w:p w:rsidR="1" w:rsidR="2"><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:t>b</w:t></w:r></w:p>',
  // inserts copy it and delete removes it, so the result alone would not show it
  'an attribute written twice, in the edited paragraph': '<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:pPr><w:jc w:val="left" w:val=\'right\'/></w:pPr><w:r><w:t>b</w:t></w:r></w:p>',
  'two xml:space on the edited <w:t>': '<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:t xml:space="default" xml:space="preserve">b</w:t></w:r></w:p>',
  'an unquoted value on the edited <w:t>': '<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:t lang=en xml:space="default">b</w:t></w:r></w:p>',
};
for (const [name, body] of Object.entries(ALREADY_BROKEN)) {
  test(`refuse: every edit of a document.xml that already has ${name}, file and ledger unchanged`, () => {
    const { file } = sandbox(miniDocx(body));
    const doc = bo.open(file, A);
    const id = doc.ids[1].id;
    for (const op of FOUR_OPS) {
      refused(file, () => bo.edit(doc, { ...op, text: op.text && 'x ', chunk: id }, A), /word\/document\.xml already has broken tags: edit refused/);
    }
    // reading it is as before
    assert.equal(bo.find(doc, 'b').length, 1);
    bo.cite(doc, id, 'b', A);
    assert.equal(bo.history(file).length, 2);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  });
}

// broken in a way the tag reader cannot follow: still read and cited as before (D31), never edited
const UNREADABLE = {
  'a tag inside an unfinished tag': [`<w:p><mc:Choice <w:br/>${T('a')}</w:p>`, ['\na']],
  'a comment with no end after the text': [`<w:p>${T('a')}<!-- never</w:p><w:p>${T('b')}</w:p>`, ['a', 'b']],
  'a tag with no end': [`<w:p>${T('a')}<w:x </w:p><w:p>${T('b')}</w:p>`, ['a', 'b']],
  'an attribute value with no end': [`<w:p>${T('a')}</w:p><w:p x="1>${T('b')}</w:p>`, ['a', 'b']],
  'a raw < in an attribute value': ['<w:p><w:r><w:t w:x="a>b<c">hi</w:t></w:r></w:p>', ['b<c">hi']],
};
for (const [name, [body, read]] of Object.entries(UNREADABLE)) {
  test(`refuse: ${name} is read as before, and every edit refused`, () => {
    const { file } = sandbox(miniDocx(body));
    const doc = bo.open(file, A);
    assert.deepEqual(paragraphs(docXml(file)).map((p) => p.text), read);
    for (const op of FOUR_OPS) refused(file, () => bo.edit(doc, { ...op, chunk: doc.ids[0].id }, A), /broken (tags|markup)/);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  });
}

test('an edit is accepted beside tags whose attributes only look repeated', () => {
  const odd = '<w14:a x="y=1" y=">" z=\'say "x"\' q="x=\'1\' x=\'2\'" w:val="1" w14:val="2" X="3"\n\t n = \'4\' />';
  const { file } = sandbox(miniDocx(`${odd}<w:p><w:r><w:t>a</w:t></w:r></w:p>`));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[0].id, text: 'b ' }, A);
  assert.ok(docXml(file).includes(odd));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

// one tag with very many attributes, sound and with the last name repeated
test('refuse: hostile markup, one tag with very many attributes, is checked in linear time', () => {
  const many = Array.from({ length: 10 * N }, (_, i) => ` x${i}="1"`).join('');
  for (const [xml, sound] of [[`<a${many}/>`, true], [`<a${many} x0="2"/>`, false], [`<a${many}${rep(' ', 10 * N)}y/>`, false]]) {
    let got;
    const ms = cpuMs(() => { got = soundTags(xml); });
    assert.equal(got, sound);
    assert.ok(ms < BUDGET_MS, `took ${ms.toFixed(0)} ms CPU`);
  }
});

test('an edit is accepted beside comments, CDATA, instructions and > in attribute values', () => {
  const odd = '<!-- </x> --><?pi <y> ?><![CDATA[</z>]]><w14:a w14:b="1>2"/>';
  const { file } = sandbox(miniDocx(`${odd}<w:p><w:r><w:t>a</w:t></w:r></w:p>`));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[0].id, text: 'b' }, A);
  assert.ok(docXml(file).includes(odd));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

const HOSTILE_MARKUP = {
  'comments with no end': rep('<!--', N),
  'CDATA with no end': rep('<![CDATA[', N),
  'instructions with no end': rep('<?', N),
  'a long tag name with no end': '<' + rep('a', 50 * N),
  'many attributes and no end': '<a ' + rep('x="1" ', N),
  'many tags with an attribute value with no end': rep('<a x="', N),
  'a doctype with many comments and no end': '<!DOCTYPE a [' + rep('<!---->', N) + rep('"', N | 1),
  'deeply nested tags': rep('<a>', 5 * N) + rep('</a>', 5 * N),
};
for (const [name, xml] of Object.entries(HOSTILE_MARKUP)) {
  test(`refuse: hostile markup, ${name}, is checked in linear time`, () => {
    const ms = cpuMs(() => soundTags(xml));
    assert.ok(ms < BUDGET_MS, `took ${ms.toFixed(0)} ms CPU`);
  });
}

const HOSTILE_PPR = {
  'deeply nested pPr that never closes': rep('<w:pPr>', 5 * N),
  'deeply nested pPr': rep('<w:pPr>', 5 * N) + rep('</w:pPr>', 5 * N),
  'many unclosed section breaks': '<w:pPr>' + rep('<w:sectPr>', 5 * N) + '</w:pPr>',
  'many tracked changes': '<w:pPr>' + rep('<w:pPrChange><w:pPr></w:pPr></w:pPrChange>', N) + '</w:pPr>',
  'a comment with no end': '<w:pPr><!--' + rep('<!--', N),
};
for (const [name, inner] of Object.entries(HOSTILE_PPR)) {
  test(`refuse: hostile reference paragraph, ${name}, is copied or refused in linear time`, () => {
    const xml = bodyXml(`<w:p>${inner}<w:r><w:t>a</w:t></w:r></w:p>`);
    const p = paragraphs(xml)[0];
    const ms = cpuMs(() => { try { insertAfter(xml, p, 'x'); } catch (e) { assert.match(e.message, /broken markup|tracked changes/); } });
    assert.ok(ms < BUDGET_MS, `took ${ms.toFixed(0)} ms CPU`);
  });
}

// ---------------------------------------------------------------- 9. tracked changes block every edit (D33)
const P = (inner) => `<w:p>${inner}</w:p>`;
const BY_WHO = 'w:author="a" w:date="2026-01-01T00:00:00Z"';
const TRACKED = /the document has tracked changes that are not accepted or rejected yet: edit refused, settle them in Word first/;
const mark = (n, inner) => (inner === undefined ? `<${n} w:id="9" ${BY_WHO}/>` : `<${n} w:id="9" ${BY_WHO}>${inner}</${n}>`);
const inPPr = (x) => P(`<w:pPr>${x}</w:pPr>${T('other')}`);
const inTable = (tblPr, trPr, tcPr) => `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid><w:gridCol w:w="1"/></w:tblGrid><w:tr><w:trPr>${trPr}</w:trPr><w:tc><w:tcPr>${tcPr}</w:tcPr>${P(T('cell'))}</w:tc></w:tr></w:tbl>`;
// one of each revision record, each away from the paragraph that is edited
const REVISIONS = {
  'w:ins': P(mark('w:ins', T('new'))),
  'w:del': P(mark('w:del', '<w:r><w:delText>old</w:delText></w:r>')),
  'w:moveFrom': P(mark('w:moveFrom', T('moved'))),
  'w:moveTo': P(mark('w:moveTo', T('moved'))),
  'w:moveFromRangeStart': P(`<w:moveFromRangeStart w:id="1" w:name="m" ${BY_WHO}/>${T('x')}`),
  'w:moveFromRangeEnd': P(`<w:moveFromRangeEnd w:id="1"/>${T('x')}`),
  'w:moveToRangeStart': P(`<w:moveToRangeStart w:id="1" w:name="m" ${BY_WHO}/>${T('x')}`),
  'w:moveToRangeEnd': P(`<w:moveToRangeEnd w:id="1"/>${T('x')}`),
  'w:pPrChange': inPPr(mark('w:pPrChange', '<w:pPr/>')),
  'w:rPrChange': P(`<w:r><w:rPr>${mark('w:rPrChange', '<w:rPr/>')}</w:rPr><w:t>x</w:t></w:r>`),
  'w:sectPrChange': inPPr(`<w:sectPr>${mark('w:sectPrChange', '<w:sectPr/>')}</w:sectPr>`),
  'w:tblPrChange': inTable(mark('w:tblPrChange', '<w:tblPr/>'), '', ''),
  'w:tblPrExChange': `<w:tbl><w:tr><w:tblPrEx>${mark('w:tblPrExChange', '<w:tblPrEx/>')}</w:tblPrEx><w:tc>${P(T('c'))}</w:tc></w:tr></w:tbl>`,
  'w:tblGridChange': '<w:tbl><w:tblGrid><w:tblGridChange w:id="1"><w:tblGrid/></w:tblGridChange></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>',
  'w:trPrChange': inTable('', mark('w:trPrChange', '<w:trPr/>'), ''),
  'w:tcPrChange': inTable('', '', mark('w:tcPrChange', '<w:tcPr/>')),
  'w:numberingChange': inPPr(`<w:numPr>${mark('w:numberingChange')}</w:numPr>`),
  'w:cellIns': inTable('', '', mark('w:cellIns')),
  'w:cellDel': inTable('', '', mark('w:cellDel')),
  'w:cellMerge': inTable('', '', mark('w:cellMerge')),
  'an inserted table row': inTable('', mark('w:ins'), ''),
  'an inserted paragraph mark': inPPr(`<w:rPr>${mark('w:ins')}</w:rPr>`),
  'w:customXmlInsRangeStart': P(`<w:customXmlInsRangeStart w:id="1" ${BY_WHO}/>${T('x')}`),
  'w:customXmlInsRangeEnd': P(`<w:customXmlInsRangeEnd w:id="1"/>${T('x')}`),
  'w:customXmlDelRangeStart': P(`<w:customXmlDelRangeStart w:id="1" ${BY_WHO}/>${T('x')}`),
  'w:customXmlDelRangeEnd': P(`<w:customXmlDelRangeEnd w:id="1"/>${T('x')}`),
  'w:customXmlMoveFromRangeStart': P(`<w:customXmlMoveFromRangeStart w:id="1" ${BY_WHO}/>${T('x')}`),
  'w:customXmlMoveFromRangeEnd': P(`<w:customXmlMoveFromRangeEnd w:id="1"/>${T('x')}`),
  'w:customXmlMoveToRangeStart': P(`<w:customXmlMoveToRangeStart w:id="1" ${BY_WHO}/>${T('x')}`),
  'w:customXmlMoveToRangeEnd': P(`<w:customXmlMoveToRangeEnd w:id="1"/>${T('x')}`),
  'w14:conflictIns': P(mark('w14:conflictIns', T('x'))),
  'w14:conflictDel': P(mark('w14:conflictDel', T('x'))),
};
for (const [name, rec] of Object.entries(REVISIONS)) {
  test(`refuse: every edit of a document with an outstanding ${name}; reading it works`, () => {
    const { file } = sandbox(miniDocx(`${P(T('hello'))}${rec}`));
    const doc = bo.open(file, A);
    const id = doc.ids[0].id;
    for (const op of FOUR_OPS) refused(file, () => bo.edit(doc, { ...op, chunk: id }, A), TRACKED);
    assert.equal(bo.find(doc, 'hello').length, 1);
    bo.cite(doc, id, 'hello', A);
    assert.equal(bo.history(file).length, 2);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  });
}

test('Track Changes merely switched on, nothing outstanding: every edit works, on paragraphs with no change waiting', () => {
  const settings = [{ name: 'word/settings.xml', data: Buffer.from('<w:settings xmlns:w="u"><w:trackRevisions/></w:settings>') }];
  const { file } = sandbox(miniDocx(`${P(T('hello'))}${P(T('two'))}${P(T('three'))}`, {}, settings));
  const doc = bo.open(file, A);
  const [one, two] = doc.ids.map((x) => x.id);
  bo.edit(doc, { op: 'replace', chunk: one, text: 'bye' }, A);
  bo.edit(doc, { op: 'insertAfter', chunk: one, text: 'x' }, A);
  bo.edit(doc, { op: 'insertBefore', chunk: one, text: 'y' }, A);
  bo.edit(doc, { op: 'delete', chunk: two }, A);
  assert.deepEqual(texts(file), ['y', 'bye', 'x', '', 'three']);
  assert.equal((docXml(file).match(/<w:(ins|del) /g) ?? []).length, 8);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('text moved away (w:moveFrom) is not part of the reading: find and cite never see it', () => {
  const from = mark('w:moveFrom', `${T('Pay in thirty days.')}<w:r><w:tab/><w:br/></w:r>`);
  const { file } = sandbox(miniDocx(`${P(`${from}${T('Other text.')}`)}${P(mark('w:moveTo', T('Pay in thirty days.')))}${mark('w:moveFrom', P(T('whole paragraph gone')))}`));
  const doc = bo.open(file, A);
  assert.deepEqual(paragraphs(docXml(file)).map((p) => p.text), ['Other text.', 'Pay in thirty days.', '']);
  assert.deepEqual(bo.find(doc, 'thirty').map((h) => h.chunk), [doc.ids[1].id]);
  assert.deepEqual(bo.find(doc, 'gone'), []);
  refused(file, () => bo.cite(doc, doc.ids[0].id, 'thirty', A), /quote is not in that chunk/);
  refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[0].id, text: 'x' }, A), TRACKED);
});

// ---------------------------------------------------------------- 10. replace changes plain text only (D32)
const SPECIAL = /the change touches text that Word fills in or keeps in a special form \(a field, a form box, an emoji\): replace refused/;
const INSERT_LOCKED = /the new paragraph would land inside a field or a special content control: insert refused/;
const DELETE_LOCKED = /paragraph is part of a field or a special content control: delete refused/;
const INSTR = (s) => `<w:r><w:instrText xml:space="preserve"> ${s} </w:instrText></w:r>`;
const FIELD = (result, code = 'PAGE') => `${FC('begin')}${INSTR(code)}${FC('separate')}${result}${FC('end')}`;
const SDT = (pr, content) => `<w:sdt><w:sdtPr>${pr}</w:sdtPr><w:sdtEndPr/><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const FORMS = {
  'data binding': '<w:dataBinding w:xpath="/a" w:storeItemID="x"/>',
  'a dropdown': '<w:dropDownList><w:listItem w:value="a"/></w:dropDownList>',
  'a combo box': '<w:comboBox/>',
  'a date': '<w:date><w:dateFormat w:val="d"/></w:date>',
  'a checkbox': '<w14:checkbox><w14:checked w14:val="0"/></w14:checkbox>',
  'a plain-text form field': '<w:text/>',
  'a lock': '<w:lock w:val="sdtLocked"/>',
  'a docPart gallery': '<w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj>',
  'a placeholder shown': '<w:showingPlcHdr/>',
  'something unknown': '<w:richText/><w15:repeatingSection/>',
};

// [name, the paragraph, the text it reads as, a new text that touches the special piece]
const TOUCHED = [
  ['the end of a paragraph that ends in a field (the reproduced blocker)', `${T('This is page ')}${FIELD(T('1'))}`, 'This is page 1', 'This is page 1 of the CONTRACT.'],
  ['a field result', `${T('page ')}${FIELD(T('12'))}${T(' end')}`, 'page 12 end', 'page 13 end'],
  ['the start of a paragraph that starts with a field', `${FIELD(T('1'))}${T(' end')}`, '1 end', 'x1 end'],
  ['the border between two runs of one field result', `${FIELD(`${T('ab')}${T('cd')}`)}`, 'abcd', 'abXcd'],
  ['a removal that runs from plain text into a field', `${T('page ')}${FIELD(T('12'))}`, 'page 12', 'pag'],
  ['a w:fldSimple', `${T('on ')}<w:fldSimple w:instr=" DATE ">${T('1 May')}</w:fldSimple>`, 'on 1 May', 'on 2 May'],
  ['a form box (FORMTEXT)', `${T('name ')}${FC('begin', '<w:ffData><w:textInput/></w:ffData>')}${INSTR('FORMTEXT')}${FC('separate')}${T('Ann')}${FC('end')}`, 'name Ann', 'name Bob'],
  ['text kept in an AlternateContent', `${T('hi ')}<mc:AlternateContent><mc:Choice Requires="wps">${T('ten')}</mc:Choice></mc:AlternateContent>`, 'hi ten', 'hi six'],
  ['a ruby base', `<w:r><w:ruby><w:rt>${T('r')}</w:rt><w:rubyBase>${T('base')}</w:rubyBase></w:ruby></w:r>`, 'rbase', 'rbasf'],
  ['a customXml element', `<w:customXml w:element="a">${T('abc')}</w:customXml>`, 'abc', 'abd'],
  ['a container nothing knows', `<w:r><w:pict><w:new>${T('abc')}</w:new></w:pict></w:r>`, 'abc', 'abd'],
  ['a wrapper sdt inside a w:fldSimple', `<w:fldSimple w:instr="x">${SDT('<w:richText/>', T('abc'))}</w:fldSimple>`, 'abc', 'abd'],
  ['a field that never ends', `${T('a ')}${FC('begin')}${T('bc')}`, 'a bc', 'a bd'],
  ['text before a field end with no begin', `${T('ab')}${FC('end')}${T('cd')}`, 'abcd', 'aXcd'],
  ['a fldChar of an unknown type', `${T('ab')}${FC('odd')}${T('cd')}`, 'abcd', 'aXcd'],
  ['an empty field result at the only place to write', `${FIELD('<w:r><w:t></w:t></w:r>')}`, '', 'x'],
  ...Object.entries(FORMS).map(([n, pr]) => [`a content control with ${n}`, `${T('a ')}${SDT(pr, T('val'))}`, 'a val', 'a vax']),
  ['a form control inside a wrapper control', SDT('<w:richText/>', SDT('<w:date/>', T('May'))), 'May', 'June'],
  ['a wrapper control inside a form control', SDT('<w:date/>', SDT('<w:richText/>', T('May'))), 'May', 'June'],
];
for (const [name, inner, was, next] of TOUCHED) {
  test(`refuse: replace that touches ${name}`, () => {
    const { file } = sandbox(miniDocx(`${P(inner)}${P(T('tail'))}`));
    const doc = bo.open(file, A);
    assert.equal(paragraphs(docXml(file))[0].text, was);
    refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[0].id, text: next }, A), SPECIAL);
  });
}

test('refuse: replace of a paragraph inside a field that spans paragraphs, or inside a form content control', () => {
  const toc = `${P(`${FC('begin')}${INSTR('TOC')}${FC('separate')}${T('Contents one')}`)}${P(T('Contents two'))}${P(`${T('last')}${FC('end')}`)}`;
  const body = `${toc}${SDT('<w:date/>', P(T('May')))}<w:tbl><w:tr>${SDT('<w:lock w:val="contentLocked"/>', `<w:tc>${P(T('locked cell'))}</w:tc>`)}</w:tr></w:tbl>${P(T('tail'))}`;
  const { file } = sandbox(miniDocx(body));
  const doc = bo.open(file, A);
  for (const i of [0, 1, 2, 3, 4]) {
    refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[i].id, text: 'changed' }, A), SPECIAL);
  }
  bo.edit(doc, { op: 'replace', chunk: doc.ids[5].id, text: 'end' }, A);
});

test('refuse: an empty paragraph inside a field or a form content control takes no new words', () => {
  const { file } = sandbox(miniDocx(`${P(FC('begin'))}<w:p/>${P(FC('end'))}${SDT('<w:date/>', '<w:p/>')}`));
  const doc = bo.open(file, A);
  for (const i of [1, 3]) refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[i].id, text: 'x' }, A), SPECIAL);
});

test('insert and delete around a field that spans paragraphs', () => {
  const body = `${P(T('before'))}${P(`${FC('begin')}${INSTR('TOC')}${FC('separate')}${T('one')}`)}${P(T('two'))}${P(`${T('three')}${FC('end')}`)}${P(`${T('whole ')}${FIELD(T('1'))}`)}`;
  const { file } = sandbox(miniDocx(body));
  const doc = bo.open(file, A);
  const [before, first, mid, last, whole] = doc.ids.map((x) => x.id);
  const ins = (op, chunk) => () => bo.edit(doc, { op, chunk, text: 'new' }, A);
  for (const [op, chunk] of [['insertAfter', first], ['insertBefore', mid], ['insertAfter', mid], ['insertBefore', last]]) refused(file, ins(op, chunk), INSERT_LOCKED);
  for (const chunk of [first, mid, last]) refused(file, () => bo.edit(doc, { op: 'delete', chunk }, A), DELETE_LOCKED);
  ins('insertBefore', first)();
  ins('insertAfter', last)();
  ins('insertAfter', before)();
  bo.edit(doc, { op: 'delete', chunk: whole }, A);
  assert.deepEqual(paragraphs(docXml(file)).map((p) => p.text), ['before', 'new', 'new', 'one', 'two', 'three', 'new']);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('refuse: delete or insert where a field is unbalanced', () => {
  // a paragraph that closes one field and opens the next; a stray end; a begin that never ends
  const two = `${P(FC('begin'))}${P(`${FC('end')}${FC('begin')}`)}${P(FC('end'))}${P(`${T('stray')}${FC('end')}`)}${P(`${T('open')}${FC('begin')}`)}${P(T('after'))}`;
  const { file } = sandbox(miniDocx(two));
  const doc = bo.open(file, A);
  for (const i of [0, 1, 2, 3, 4, 5]) refused(file, () => bo.edit(doc, { op: 'delete', chunk: doc.ids[i].id }, A), DELETE_LOCKED);
  refused(file, () => bo.edit(doc, { op: 'insertAfter', chunk: doc.ids[4].id, text: 'x' }, A), INSERT_LOCKED);
  refused(file, () => bo.edit(doc, { op: 'insertAfter', chunk: doc.ids[5].id, text: 'x' }, A), INSERT_LOCKED);
});

test('insert and delete in a form content control around whole paragraphs; a wrapper one is editable', () => {
  const body = `${P(T('a'))}${SDT(FORMS['a docPart gallery'], `${P(T('one'))}${P(T('two'))}`)}${SDT('<w:id w:val="1"/><w:tag w:val="goog_rdk_0"/>', P(T('wrapped')))}`;
  const { file } = sandbox(miniDocx(body));
  const doc = bo.open(file, A);
  const [a, one, two, wrapped] = doc.ids.map((x) => x.id);
  for (const [op, chunk] of [['insertBefore', one], ['insertAfter', one], ['insertAfter', two]]) {
    refused(file, () => bo.edit(doc, { op, chunk, text: 'x' }, A), INSERT_LOCKED);
  }
  for (const chunk of [one, two]) refused(file, () => bo.edit(doc, { op: 'delete', chunk }, A), DELETE_LOCKED);
  bo.edit(doc, { op: 'insertAfter', chunk: a, text: 'b' }, A);
  bo.edit(doc, { op: 'insertBefore', chunk: wrapped, text: 'c' }, A);
  bo.edit(doc, { op: 'replace', chunk: wrapped, text: 'WRAPPED' }, A);
  bo.edit(doc, { op: 'delete', chunk: wrapped }, A);
  assert.deepEqual(paragraphs(docXml(file)).map((p) => p.text), ['a', 'b', 'one', 'two', 'c']);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

const REFUSED = /refused/;
const HOSTILE_SPECIAL = {
  'many field begins, never ended': rep(FC('begin'), N),
  'many field ends and texts': rep(`${T('a')}${FC('end')}`, N),
  'many fields nested': rep(FC('begin'), N) + rep(FC('end'), N),
  'deeply nested content controls': rep('<w:sdt><w:sdtContent>', N) + T('a') + rep('</w:sdtContent></w:sdt>', N),
  'deeply nested hyperlinks, then many texts': rep('<w:hyperlink>', N) + rep(T('a'), N) + rep('</w:hyperlink>', N),
  'many open tags, then many close tags that match none': rep('<w:a>', N) + rep('</w:b>', N),
  'many tabs in moveFrom that never closes': rep('<w:moveFrom >', N) + T('a'),
  'many moveFrom ranges': rep('<w:moveFrom></w:moveFrom>', N) + rep(T('a'), N),
  'deeply nested moveFrom': rep('<w:moveFrom>', N) + T('a') + rep('</w:moveFrom>', N),
  'many marks between many runs': rep(`${T('a')}<w:r><w:sym/></w:r>`, N),
  'a drawing with very many tags': `${T('a')}<w:r><w:drawing>${rep('<a:b/>', N)}</w:drawing></w:r>`,
  'many hyphens': rep('<w:r><w:noBreakHyphen/></w:r>', N) + T('a'),
};
for (const [name, inner] of Object.entries(HOSTILE_SPECIAL)) {
  test(`refuse: hostile xml, ${name}, is edited or refused in linear time`, () => {
    const xml = bodyXml(`${P(inner)}${P(T('z'))}`);
    const ms = cpuMs(() => {
      const ps = paragraphs(xml);
      // one character appended: rewriting every run of a huge paragraph is its own known slowness (D28)
      try { replaceText(xml, ps[0], `${ps[0].text}q`); } catch (e) { assert.match(e.message, REFUSED); }
    });
    assert.ok(ms < BUDGET_MS, `replace took ${ms.toFixed(0)} ms CPU`);
    // every other op reads the whole document the same way
    const ms2 = cpuMs(() => {
      try { docx.deleteParagraph(xml, paragraphs(xml)[0]); } catch (e) { assert.match(e.message, REFUSED); }
    });
    assert.ok(ms2 < BUDGET_MS, `delete took ${ms2.toFixed(0)} ms CPU`);
  });
}

// ---------------------------------------------------------------- 11. replace never reaches across something that is not text (D32)
const MARK = /something that is not text \(a check box, footnote mark, picture, symbol or equation\) sits there.*replace refused/;
const inRun = (x) => `<w:r>${x}</w:r>`;
const CHECKBOX = `${FC('begin', '<w:ffData><w:checkBox><w:default w:val="1"/></w:checkBox></w:ffData>')}${INSTR('FORMCHECKBOX')}${FC('separate')}${FC('end')}`;
const FOOTNOTE = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="2"/></w:r>';
// everything that is not known to be harmless, unknown names included
const MARKS = {
  'a check box (FORMCHECKBOX)': CHECKBOX,
  'a footnote reference': FOOTNOTE,
  'an endnote reference': inRun('<w:endnoteReference w:id="2"/>'),
  'an inline picture': inRun('<w:drawing><wp:inline><wp:extent cx="1" cy="1"/><a:graphic/></wp:inline></w:drawing>'),
  'a w:pict': inRun('<w:pict><v:shape/></w:pict>'),
  'a symbol (w:sym)': inRun('<w:sym w:font="Wingdings" w:char="F0FE"/>'),
  'an equation (m:oMath)': '<m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath>',
  'a picture in mc:AlternateContent': inRun('<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing/></mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent>'),
  'a soft hyphen': inRun('<w:softHyphen/>'),
  'an element nothing knows': '<w:whatever/>',
  'an empty w:fldSimple': '<w:fldSimple w:instr=" XE "/>',
  'an empty content control that is not a mere wrapper': SDT('<w:picture/>', ''),
};
const inP = (inner, next) => { const xml = bodyXml(P(inner)); return replaceText(xml, paragraphs(xml)[0], next); };

for (const [name, mark] of Object.entries(MARKS)) {
  test(`replace: ${name} is never crossed; each side is editable and the new words stay on their side`, () => {
    const inner = `${T('cat')}${mark}${T(' sat')}`;
    assert.equal(paragraphs(bodyXml(P(inner)))[0].text, 'cat sat');
    for (const next of ['dogstood', 'ca-sat', 'cats sat']) assert.throws(() => inP(inner, next), MARK, next); // the last: inserted at the mark
    const same = (next, left, right) => assert.equal(inP(inner, next), bodyXml(P(`${T(left)}${mark}${T(right)}`)), next);
    same('dog sat', 'dog', ' sat'); // ends at the mark
    same('ca sat', 'ca', ' sat'); // removed up to the mark
    same('cat-sat', 'cat', '-sat'); // starts at the mark
    same('catsat', 'cat', 'sat');
    same('cat ran', 'cat', ' ran');
    same('dog stood', 'dog', ' stood'); // two changes, one on each side
    // plain text on one side only: an insertion at the mark goes to that side
    assert.equal(inP(`${mark}${T('sat')}`, 'a sat'), bodyXml(P(`${mark}${T('a sat')}`)));
    assert.equal(inP(`${T('cat')}${mark}`, 'cats'), bodyXml(P(`${T('cats')}${mark}`)));
  });
}

test('replace: a mark between two <w:t> of one run is a mark too', () => {
  const inner = '<w:r><w:t>cat</w:t><w:footnoteReference w:id="2"/><w:t> sat</w:t></w:r>';
  assert.throws(() => inP(inner, 'cats sat'), MARK);
  assert.throws(() => inP(inner, 'dogstood'), MARK);
  assert.equal(paragraphs(inP(inner, 'dog stood'))[0].text, 'dog stood');
  assert.equal(inP(inner, 'cat ran'), bodyXml(P(inner.replace('<w:t> sat', '<w:t xml:space="preserve"> ran'))));
});

test('replace: comments, bookmarks and the other harmless elements can be crossed, and written next to', () => {
  const harmless = [
    '<w:bookmarkStart w:id="0" w:name="a"/>', '<w:bookmarkEnd w:id="0"/>', '<w:commentRangeStart w:id="1"/>', '<w:commentRangeEnd w:id="1"/>',
    '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="1"/></w:r>', '<w:proofErr w:type="spellStart"/>',
    '<w:permStart w:id="2" w:edGrp="everyone"/>', '<w:permEnd w:id="2"/>', '<w:r><w:lastRenderedPageBreak/></w:r>',
  ];
  for (const piece of harmless) {
    const inner = `${T('cat')}${piece}${T(' sat')}`;
    assert.equal(paragraphs(inP(inner, 'cats sat'))[0].text, 'cats sat', piece);
    assert.equal(paragraphs(inP(inner, 'dog stood'))[0].text, 'dog stood', piece);
  }
  // hyperlink, smart tag and wrapper control, with their property elements
  for (const wrap of [(x) => `<w:hyperlink r:id="r1">${x}</w:hyperlink>`, (x) => `<w:smartTag w:element="a"><w:smartTagPr><w:attr w:name="a" w:val="b"/></w:smartTagPr>${x}</w:smartTag>`, (x) => SDT('<w:rPr><w:b/></w:rPr><w:id w:val="1"/>', x)]) {
    const inner = `${T('cat')}${wrap(T(' sat'))}`;
    assert.equal(paragraphs(inP(inner, 'dog stood'))[0].text, 'dog stood');
    assert.equal(paragraphs(inP(inner, 'cats sat'))[0].text, 'cats sat');
  }
});

test('refuse: a form line of check boxes keeps each box beside its own words', () => {
  const line = `${CHECKBOX}${T(' Yes ')}${CHECKBOX}${T(' No')}`;
  const { file } = sandbox(miniDocx(`${P(line)}${P(`${T('cat')}${FOOTNOTE}${T(' sat')}`)}`));
  const doc = bo.open(file, A);
  const [form, note] = doc.ids.map((x) => x.id);
  const rep = (chunk, text) => () => bo.edit(doc, { op: 'replace', chunk, text }, A);
  refused(file, rep(form, ' AgreeDisagree'), MARK);
  refused(file, rep(note, 'dogstood'), MARK);
  refused(file, rep(note, 'cats sat'), MARK);
  rep(form, ' Agree  Disagree')(); // both words at once: two changes
  rep(note, 'dog stood')();
  assert.equal(docXml(file), bodyXml(`${P(`${CHECKBOX}${T(' Agree ')}${CHECKBOX}${T(' Disagree')}`)}${P(`${T('dog')}${FOOTNOTE}${T(' stood')}`)}`));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

// ---------------------------------------------------------------- 12. a non-breaking hyphen is read as "-"
const NBH = inRun('<w:noBreakHyphen/>');

test('a non-breaking hyphen is read as "-", stays where it is, and cannot be removed', () => {
  const inner = `${T('the co')}${NBH}${T('op shop')}`;
  const { file } = sandbox(miniDocx(P(inner)));
  const doc = bo.open(file, A);
  const [id] = doc.ids.map((x) => x.id);
  const rep = (text) => () => bo.edit(doc, { op: 'replace', chunk: id, text }, A);
  assert.equal(paragraphs(docXml(file))[0].text, 'the co-op shop');
  assert.equal(bo.find(doc, 'co-op')[0].chunk, id);
  assert.deepEqual(bo.find(doc, 'coop'), []);
  refused(file, rep('the co-op shop'), /edit changes nothing/);
  for (const text of ['the coop shop', 'the co op shop']) refused(file, rep(text), /removes a non-breaking hyphen "-" \(the paragraph has 1, the new text 0\)/);
  rep('our co-op shop')();
  rep('our co-op store')();
  assert.equal(docXml(file), bodyXml(P(`${T('our co')}${NBH}${T('op store')}`)));
  rep('co-op our store')(); // the words around it move, the hyphen element does not
  assert.equal(docXml(file), bodyXml(P(`${T('co')}${NBH}${T('op our store')}`)));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('a non-breaking hyphen is ignored in <w:pPr> and in moved-away text, and a paragraph of only hyphens takes words beside one', () => {
  const xml = bodyXml(`<w:p><w:pPr><w:noBreakHyphen/></w:pPr>${T('a')}<w:moveFrom w:id="1">${NBH}</w:moveFrom><w:r><w:noBreakHyphen /></w:r></w:p>${P(NBH)}`);
  const ps = paragraphs(xml);
  assert.deepEqual(ps.map((p) => p.text), ['a-', '-']);
  const only = bodyXml(P(NBH)); // no tracked change here: those refuse every edit
  const xAfter = '<w:r><w:noBreakHyphen/><w:t xml:space="preserve">x</w:t></w:r>';
  assert.equal(replaceText(only, paragraphs(only)[0], '-x'), bodyXml(P(xAfter)));
});

// ---------------------------------------------------------------- 13. delete refuses a paragraph that holds a form piece
const FORM_PIECE = /paragraph holds a form piece \(a date picker, check box, drop-down, fill-in box or the like\): delete refused, remove it in Word/;
const FORMTEXT = `${FC('begin', '<w:ffData><w:textInput/></w:ffData>')}${INSTR('FORMTEXT')}${FC('separate')}${T('Ann')}${FC('end')}`;
const BOXED = (x) => `<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${x}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
const PIECES = {
  ...Object.fromEntries(Object.entries(FORMS).map(([n, pr]) => [`a content control with ${n}`, SDT(pr, T('val'))])),
  'an empty date picker': SDT('<w:date/>', ''),
  'an empty drop-down with no content element': '<w:sdt><w:sdtPr><w:id w:val="3"/><w:dropDownList/></w:sdtPr></w:sdt>',
  'a form control inside a wrapper control': SDT('<w:richText/>', SDT('<w:date/>', T('May'))),
  'a form control inside a citation': SDT('<w:citation/>', SDT('<w:date/>', T('May'))),
  'a form control inside a hyperlink': `<w:hyperlink r:id="r1">${SDT('<w14:checkbox/>', T('x'))}</w:hyperlink>`,
  'an old-style text field': FORMTEXT,
  'an old-style check box': CHECKBOX,
};
for (const [name, piece] of Object.entries(PIECES)) {
  test(`refuse: delete of a paragraph that holds ${name}`, () => {
    const { file } = sandbox(miniDocx(`${P(`${T('Field: ')}${piece}`)}${P(T('tail'))}`));
    const doc = bo.open(file, A);
    refused(file, () => bo.edit(doc, { op: 'delete', chunk: doc.ids[0].id }, A), FORM_PIECE);
    bo.edit(doc, { op: 'delete', chunk: doc.ids[1].id }, A); // the neighbour is free
  });
}

test('refuse: delete of a paragraph with a form piece in a text box inside it', () => {
  for (const piece of [SDT('<w:date/>', T('May')), FORMTEXT]) {
    const { file } = sandbox(miniDocx(`${P(`${T('host')}${BOXED(P(piece))}`)}${P(T('tail'))}`));
    const doc = bo.open(file, A);
    refused(file, () => bo.edit(doc, { op: 'delete', chunk: doc.ids[0].id }, A), FORM_PIECE);
  }
});

test('delete: a citation control, an ordinary field and a mere wrapper do not hold a paragraph back', () => {
  const cite = SDT('<w:id w:val="1"/><w:citation/>', FIELD(T('(Smith 2020)'), 'CITATION Smi20'));
  const lines = [
    cite, SDT('<w:citation/><w:lock w:val="sdtLocked"/>', T('x')), FIELD(T('7')), FIELD(T('see'), 'REF a'), FIELD(T('link'), 'HYPERLINK "u"'),
    '<w:fldSimple w:instr=" PAGE "><w:r><w:t>3</w:t></w:r></w:fldSimple>', SDT('<w:richText/>', T('plain')), '<w:sdt><w:sdtPr/><w:sdtContent/></w:sdt>',
  ];
  const { file } = sandbox(miniDocx(`${lines.map((x) => P(`${T('a ')}${x}`)).join('')}${P(T('tail'))}`));
  const doc = bo.open(file, A);
  for (const { id } of doc.ids.slice(0, -1)) bo.edit(doc, { op: 'delete', chunk: id }, A);
  assert.equal(docXml(file), bodyXml(P(T('tail'))));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

// ---------------------------------------------------------------- 12. move takes plain paragraphs only (D42)
const PAR = (inner) => `<w:p>${inner}</w:p>`;
const run = (x) => `<w:r>${x}</w:r>`;
const move = (op, chunk, anchor) => ({ op, chunk, anchor });
/** `inner` is the body; the paragraph holding `from` is moved `op` the one holding `to`. Refused with `why`, nothing changed. */
function noMove(inner, why, { from = 'here', to = 'there', op = 'moveAfter' } = {}) {
  const { file } = sandbox(miniDocx(inner));
  const doc = bo.open(file, A);
  const held = structuredClone(doc);
  const id = (word) => doc.ids[paragraphs(docXml(file)).findIndex((p) => p.text.includes(word))].id;
  refused(file, () => bo.edit(doc, move(op, id(from), id(to)), A), why);
  assert.deepEqual(doc, held, 'the handle changed');
}
const tail = `${PAR(T('other'))}${PAR(T('there'))}`;
// what the paragraph holds besides its words, and the element the refusal names
const UNMOVABLE = {
  'a tick box': ['<w:sdt><w:sdtPr><w14:checkbox/></w:sdtPr><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>', 'w:sdt'],
  'a mere wrapper control': ['<w:sdt><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>', 'w:sdt'],
  'a form field': [`${FC('begin', '<w:ffData><w:checkBox/></w:ffData>')}${FC('end')}`, 'w:fldChar'],
  'a whole field': [`${FC('begin')}${run('<w:instrText>PAGE</w:instrText>')}${FC('end')}`, 'w:fldChar'],
  'a simple field': ['<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>', 'w:fldSimple'],
  'a picture': [run('<w:drawing><wp:inline/></w:drawing>'), 'w:drawing'],
  'a w:pict text box': [run('<w:pict><v:shape><v:textbox><w:txbxContent><w:p/></w:txbxContent></v:textbox></v:shape></w:pict>'), 'w:pict'],
  'a saved-twice piece': [run('<mc:AlternateContent><mc:Choice><w:t>e</w:t></mc:Choice></mc:AlternateContent>'), 'mc:AlternateContent'],
  'a footnote mark': [run('<w:footnoteReference w:id="2"/>'), 'w:footnoteReference'],
  'an endnote mark': [run('<w:endnoteReference w:id="2"/>'), 'w:endnoteReference'],
  'a comment range': ['<w:commentRangeStart w:id="1"/>', 'w:commentRangeStart'],
  'a comment mark': [run('<w:commentReference w:id="1"/>'), 'w:commentReference'],
  'an edit permission': ['<w:permStart w:id="1"/>', 'w:permStart'],
  'a symbol': [run('<w:sym w:font="Wingdings" w:char="F0FE"/>'), 'w:sym'],
  'a soft hyphen': [run('<w:softHyphen/>'), 'w:softHyphen'],
  'an equation': ['<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>', 'm:oMath'],
  'a smart tag': ['<w:smartTag><w:r><w:t>x</w:t></w:r></w:smartTag>', 'w:smartTag'],
  'an element nobody has heard of': ['<w:whatever/>', 'w:whatever'],
  'an unknown one inside a run': [run('<x:invented x:a="1"/>'), 'x:invented'],
  'an unknown one inside a link': ['<w:hyperlink><w:invented></w:invented></w:hyperlink>', 'w:invented'],
  'a bookmark that ends elsewhere': ['<w:bookmarkStart w:id="1" w:name="a"/>', 'w:bookmarkStart without its end'],
  'a bookmark that began elsewhere': ['<w:bookmarkEnd w:id="1"/>', 'w:bookmarkEnd without its start'],
  'two bookmark halves that are not a pair': ['<w:bookmarkStart w:id="1" w:name="a"/><w:bookmarkEnd w:id="2"/>', 'w:bookmarkEnd without its start'],
  'a bookmark ended before it begins': ['<w:bookmarkEnd w:id="1"/><w:bookmarkStart w:id="1" w:name="a"/>', 'w:bookmarkEnd without its start'],
};
for (const [name, [inner, element]] of Object.entries(UNMOVABLE)) {
  test(`move: a paragraph with ${name} is refused, by name`, () => {
    for (const op of ['moveAfter', 'moveBefore']) noMove(`${PAR(`${T('here')}${inner}`)}${tail}`, new RegExp(`^Error: move refused: the paragraph holds ${element}: move it in Word$`), { op });
  });
}

test('move: a section break in the paragraph properties is refused', () => {
  for (const sect of ['<w:sectPr/>', '<w:sectPr><w:pgSz w:w="1"/></w:sectPr>']) {
    noMove(`${PAR(`<w:pPr><w:jc w:val="center"/><w:rPr><w:b/></w:rPr>${sect}</w:pPr>${T('here')}`)}${tail}`, /^Error: move refused: the paragraph holds w:sectPr: move it in Word$/);
  }
});

test('move: only paragraphs that stand directly in the body, as the one moved and as the anchor', () => {
  const OUT = /is not directly in the body of the document \(it is in a table, text box, content control or the like\): move it in Word$/;
  const wrapped = {
    'a table cell': (p) => `<w:tbl><w:tr><w:tc>${p}${PAR(T('closing'))}</w:tc></w:tr></w:tbl>`,
    'a content control around paragraphs': (p) => `<w:sdt><w:sdtContent>${p}</w:sdtContent></w:sdt>`,
    'custom XML': (p) => `<w:customXml>${p}</w:customXml>`,
    'a text box': (p) => PAR(`<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${p}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`),
    'a branch of AlternateContent': (p) => `<mc:AlternateContent><mc:Choice>${p}</mc:Choice></mc:AlternateContent>`,
  };
  for (const [name, wrap] of Object.entries(wrapped)) {
    for (const op of ['moveAfter', 'moveBefore']) {
      noMove(`${wrap(PAR(T('here')))}${tail}`, new RegExp(`^Error: move refused: the paragraph ${OUT.source}`), { op });
      noMove(`${PAR(T('here'))}${tail}${wrap(PAR(T('inside')))}`, new RegExp(`^Error: move refused: the anchor ${OUT.source}`), { op, to: 'inside' });
    }
  }
});

test('move: not out of, and not into, a field that spans paragraphs', () => {
  const toc = `${PAR(`${FC('begin')}${run('<w:instrText>TOC</w:instrText>')}${FC('separate')}${T('entry 1')}`)}${PAR(T('entry 2'))}${PAR(`${T('entry 3')}${FC('end')}`)}`;
  const doc = `${PAR(T('here'))}${toc}${PAR(T('there'))}`;
  const OUT = /^Error: move refused: the paragraph is part of a field that spans paragraphs: move it in Word$/;
  const IN = /^Error: move refused: the paragraph would land inside a field that spans paragraphs: move it in Word$/;
  noMove(doc, OUT, { from: 'entry 2' }); // plain words, but part of the field
  noMove(doc, /holds w:fldChar: move it in Word$/, { from: 'entry 1' });
  for (const [op, to] of [['moveAfter', 'entry 1'], ['moveBefore', 'entry 2'], ['moveAfter', 'entry 2'], ['moveBefore', 'entry 3']]) noMove(doc, IN, { op, to });
  // right before the field and right after it are outside it
  const { file } = sandbox(miniDocx(doc));
  const d = bo.open(file, A);
  const ids = d.ids.map((x) => x.id);
  bo.edit(d, [move('moveAfter', ids[0], ids[3]), move('moveBefore', ids[0], ids[1])], A);
  assert.deepEqual(d.ids.map((x) => x.id), ids);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('move: tracked changes, a paragraph saved twice and a macro file refuse it, as they refuse every edit', () => {
  noMove(`${PAR(T('here'))}${tail}${PAR('<w:ins w:id="1"><w:r><w:t>new</w:t></w:r></w:ins>')}`, /tracked changes/);
  const box = (p) => `<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${p}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
  const twice = PAR(`<mc:AlternateContent><mc:Choice>${box(PAR(T('twin')))}</mc:Choice><mc:Fallback>${box(PAR(T('twin')))}</mc:Fallback></mc:AlternateContent>`);
  noMove(`${PAR(T('here'))}${tail}${twice}`, /saved twice/, { from: 'twin' });
  noMove(`${PAR(T('here'))}${tail}${twice}`, /saved twice/, { to: 'twin' });
});

test('move: the look before a forbidden element does not hide it', () => {
  const looks = ['<w:pPr><w:pStyle w:val="a"/><w:tabs><w:tab w:val="left" w:pos="1"/></w:tabs><w:rPr><w:b/></w:rPr></w:pPr>', '<w:pPr/>', ''];
  for (const pPr of looks) {
    for (const [inner, element] of [UNMOVABLE['a tick box'], UNMOVABLE['an element nobody has heard of'], UNMOVABLE['a picture']]) {
      noMove(`${PAR(`${pPr}${run(`<w:rPr><w:i/></w:rPr><w:t>here</w:t>`)}${inner}`)}${tail}`, new RegExp(`holds ${element}: move it in Word$`));
    }
  }
});

const TBL = (word) => `<w:tbl><w:tr><w:tc>${PAR(T(word))}</w:tc></w:tr></w:tbl>`;
const UNSEEN = ' <w:bookmarkStart w:id="7" w:name="t"/>\n <w:proofErr w:type="spellStart"/><w:bookmarkEnd w:id="7"/> ';

test('move: not the only paragraph between two tables, and not the last one after a table', () => {
  const APART = /^Error: move refused: the paragraph keeps two tables apart: move it in Word$/;
  const LAST = /^Error: move refused: the paragraph is the last paragraph after a table: move it in Word$/;
  for (const gap of ['', ' \n ', UNSEEN, '<!-- c -->']) {
    noMove(`${PAR(T('there'))}${TBL('a')}${gap}${PAR(T('solo'))}${gap}${TBL('b')}${PAR(T('end'))}`, APART, { from: 'solo' });
    for (const close of ['', '<w:sectPr/>', '<w:sectPr><w:pgSz w:w="1"/></w:sectPr>']) {
      noMove(`${PAR(T('there'))}${TBL('a')}${gap}${PAR(T('solo'))}${gap}${close}`, LAST, { op: 'moveBefore', from: 'solo' });
    }
  }
});

test('move: beside one table only, or with another paragraph still there, it moves', () => {
  for (const [name, body] of Object.entries({
    'before a table': `${PAR(T('there'))}${PAR(T('here'))}${TBL('a')}${PAR(T('end'))}`,
    'after a table': `${PAR(T('there'))}${TBL('a')}${PAR(T('here'))}${PAR(T('end'))}<w:sectPr/>`,
    'another before it': `${PAR(T('there'))}${TBL('a')}${PAR(T('other'))}${PAR(T('here'))}${TBL('b')}${PAR(T('end'))}`,
    'another after it': `${PAR(T('there'))}${TBL('a')}${PAR(T('here'))}${PAR(T('other'))}${TBL('b')}${PAR(T('end'))}`,
    'last, no table': `${PAR(T('there'))}${PAR(T('x'))}${PAR(T('here'))}<w:sectPr/>`,
  })) {
    const { file } = sandbox(miniDocx(body));
    const d = bo.open(file, A);
    const id = (word) => d.ids[paragraphs(docXml(file)).findIndex((p) => p.text === word)].id;
    bo.edit(d, move('moveBefore', id('here'), id('there')), A);
    assert.equal(paragraphs(docXml(file))[0].text, 'here', name);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] }, name);
  }
});
