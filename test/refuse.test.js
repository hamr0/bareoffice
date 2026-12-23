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
  A, sha, sandbox, docXml, logPath, logLines, fixture, refused, idOf, makeZip, bodyXml, miniDocx, good, patchCentral,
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
  'unclosed mc tags with no closing >': '<w:p>' + rep('<mc:AlternateContent ', N) + rep('<mc:Choice ', N) + '</w:p>',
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
test('refuse: text box host, tabs-only paragraph, tab/newline in new text; and the allowed neighbours still work', () => {
  const { file } = sandbox(fixture('special'));
  const doc = bo.open(file, A);
  const host = idOf(doc, file, 'Textbox host');
  const tabsOnly = doc.ids[paragraphs(docXml(file)).findIndex((p) => p.text === '\t')].id;
  const intro = idOf(doc, file, 'Intro');
  const rep = (chunk, text) => () => bo.edit(doc, { op: 'replace', chunk, text }, A);
  // nested text box
  refused(file, rep(host, 'Replacement for the host.'), /paragraph holds a text box: edit refused/);
  refused(file, () => bo.edit(doc, { op: 'delete', chunk: host }, A), /edit would not apply cleanly: refused/);
  // tabs-only paragraph (regression for the earlier bug): both ways in are refused
  refused(file, rep(tabsOnly, 'abc'), /edit removes a tab or line break/);
  refused(file, rep(tabsOnly, '\tabc'), /paragraph holds only tabs or line breaks: edit refused/);
  refused(file, rep(tabsOnly, 'abc\t'), /paragraph holds only tabs or line breaks: edit refused/);
  refused(file, rep(tabsOnly, '\t'), /edit changes nothing/);
  // new text may not carry a tab or newline
  refused(file, rep(intro, 'Intro\twith a tab'), /new text has a tab or line break/);
  refused(file, rep(intro, 'Intro\nwith a newline'), /new text has a tab or line break/);
  refused(file, rep(intro, 'Intro\r\nwith crlf'), /new text has a tab or line break/);
  refused(file, () => bo.edit(doc, { op: 'insertAfter', chunk: intro, text: 'a\tb' }, A), /new text has a tab or line break/);
  refused(file, () => bo.edit(doc, { op: 'insertBefore', chunk: intro, text: 'a\nb' }, A), /new text has a tab or line break/);
  // an edit that would delete a tab inside a tab-separated paragraph
  const row = idOf(doc, file, 'Name\tValue');
  refused(file, rep(row, 'NameValue\tNote'), /edit removes a tab or line break/);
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
test('refuse: an edit whose result is not well nested, though its paragraphs still match, changes nothing', () => {
  // the reader counts the tags inside these comments, so deleting the first paragraph cuts through them
  const { file } = sandbox(miniDocx('<w:p><!-- </w:p> --><w:r><w:t>a</w:t></w:r><!-- <w:p> --></w:p>'));
  const doc = bo.open(file, A);
  refused(file, () => bo.edit(doc, { op: 'delete', chunk: doc.ids[0].id }, A), /edit would break the XML tags of word\/document\.xml/);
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
const R = (t) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const P = (inner) => `<w:p>${inner}</w:p>`;
const BY_WHO = 'w:author="a" w:date="2026-01-01T00:00:00Z"';
const TRACKED = /the document has tracked changes that are not accepted or rejected yet: edit refused, settle them in Word first/;
const mark = (n, inner) => (inner === undefined ? `<${n} w:id="9" ${BY_WHO}/>` : `<${n} w:id="9" ${BY_WHO}>${inner}</${n}>`);
const inPPr = (x) => P(`<w:pPr>${x}</w:pPr>${R('other')}`);
const inTable = (tblPr, trPr, tcPr) => `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid><w:gridCol w:w="1"/></w:tblGrid><w:tr><w:trPr>${trPr}</w:trPr><w:tc><w:tcPr>${tcPr}</w:tcPr>${P(R('cell'))}</w:tc></w:tr></w:tbl>`;
// one of each revision record, each away from the paragraph that is edited
const REVISIONS = {
  'w:ins': P(mark('w:ins', R('new'))),
  'w:del': P(mark('w:del', '<w:r><w:delText>old</w:delText></w:r>')),
  'w:moveFrom': P(mark('w:moveFrom', R('moved'))),
  'w:moveTo': P(mark('w:moveTo', R('moved'))),
  'w:moveFromRangeStart': P(`<w:moveFromRangeStart w:id="1" w:name="m" ${BY_WHO}/>${R('x')}`),
  'w:moveFromRangeEnd': P(`<w:moveFromRangeEnd w:id="1"/>${R('x')}`),
  'w:moveToRangeStart': P(`<w:moveToRangeStart w:id="1" w:name="m" ${BY_WHO}/>${R('x')}`),
  'w:moveToRangeEnd': P(`<w:moveToRangeEnd w:id="1"/>${R('x')}`),
  'w:pPrChange': inPPr(mark('w:pPrChange', '<w:pPr/>')),
  'w:rPrChange': P(`<w:r><w:rPr>${mark('w:rPrChange', '<w:rPr/>')}</w:rPr><w:t>x</w:t></w:r>`),
  'w:sectPrChange': inPPr(`<w:sectPr>${mark('w:sectPrChange', '<w:sectPr/>')}</w:sectPr>`),
  'w:tblPrChange': inTable(mark('w:tblPrChange', '<w:tblPr/>'), '', ''),
  'w:tblPrExChange': `<w:tbl><w:tr><w:tblPrEx>${mark('w:tblPrExChange', '<w:tblPrEx/>')}</w:tblPrEx><w:tc>${P(R('c'))}</w:tc></w:tr></w:tbl>`,
  'w:tblGridChange': '<w:tbl><w:tblGrid><w:tblGridChange w:id="1"><w:tblGrid/></w:tblGridChange></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>',
  'w:trPrChange': inTable('', mark('w:trPrChange', '<w:trPr/>'), ''),
  'w:tcPrChange': inTable('', '', mark('w:tcPrChange', '<w:tcPr/>')),
  'w:numberingChange': inPPr(`<w:numPr>${mark('w:numberingChange')}</w:numPr>`),
  'w:cellIns': inTable('', '', mark('w:cellIns')),
  'w:cellDel': inTable('', '', mark('w:cellDel')),
  'w:cellMerge': inTable('', '', mark('w:cellMerge')),
  'an inserted table row': inTable('', mark('w:ins'), ''),
  'an inserted paragraph mark': inPPr(`<w:rPr>${mark('w:ins')}</w:rPr>`),
  'w:customXmlInsRangeStart': P(`<w:customXmlInsRangeStart w:id="1" ${BY_WHO}/>${R('x')}`),
  'w:customXmlInsRangeEnd': P(`<w:customXmlInsRangeEnd w:id="1"/>${R('x')}`),
  'w:customXmlDelRangeStart': P(`<w:customXmlDelRangeStart w:id="1" ${BY_WHO}/>${R('x')}`),
  'w:customXmlDelRangeEnd': P(`<w:customXmlDelRangeEnd w:id="1"/>${R('x')}`),
  'w:customXmlMoveFromRangeStart': P(`<w:customXmlMoveFromRangeStart w:id="1" ${BY_WHO}/>${R('x')}`),
  'w:customXmlMoveFromRangeEnd': P(`<w:customXmlMoveFromRangeEnd w:id="1"/>${R('x')}`),
  'w:customXmlMoveToRangeStart': P(`<w:customXmlMoveToRangeStart w:id="1" ${BY_WHO}/>${R('x')}`),
  'w:customXmlMoveToRangeEnd': P(`<w:customXmlMoveToRangeEnd w:id="1"/>${R('x')}`),
  'w14:conflictIns': P(mark('w14:conflictIns', R('x'))),
  'w14:conflictDel': P(mark('w14:conflictDel', R('x'))),
};
for (const [name, rec] of Object.entries(REVISIONS)) {
  test(`refuse: every edit of a document with an outstanding ${name}; reading it works`, () => {
    const { file } = sandbox(miniDocx(`${P(R('hello'))}${rec}`));
    const doc = bo.open(file, A);
    const id = doc.ids[0].id;
    for (const op of FOUR_OPS) refused(file, () => bo.edit(doc, { ...op, chunk: id }, A), TRACKED);
    assert.equal(bo.find(doc, 'hello').length, 1);
    bo.cite(doc, id, 'hello', A);
    assert.equal(bo.history(file).length, 2);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  });
}

test('Track Changes merely switched on, nothing outstanding: every edit works', () => {
  const settings = [{ name: 'word/settings.xml', data: Buffer.from('<w:settings xmlns:w="u"><w:trackRevisions/></w:settings>') }];
  const { file } = sandbox(miniDocx(`${P(R('hello'))}${P(R('two'))}`, {}, settings));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[0].id, text: 'bye' }, A);
  bo.edit(doc, { op: 'insertAfter', chunk: doc.ids[0].id, text: 'x' }, A);
  bo.edit(doc, { op: 'insertBefore', chunk: doc.ids[0].id, text: 'y' }, A);
  bo.edit(doc, { op: 'delete', chunk: doc.ids[0].id }, A);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('text moved away (w:moveFrom) is not part of the reading: find and cite never see it', () => {
  const from = mark('w:moveFrom', `${R('Pay in thirty days.')}<w:r><w:tab/><w:br/></w:r>`);
  const { file } = sandbox(miniDocx(`${P(`${from}${R('Other text.')}`)}${P(mark('w:moveTo', R('Pay in thirty days.')))}${mark('w:moveFrom', P(R('whole paragraph gone')))}`));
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
const FC = (type, extra = '') => `<w:r><w:fldChar w:fldCharType="${type}"${extra ? `>${extra}</w:fldChar>` : '/>'}</w:r>`;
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
  ['the end of a paragraph that ends in a field (the reproduced blocker)', `${R('This is page ')}${FIELD(R('1'))}`, 'This is page 1', 'This is page 1 of the CONTRACT.'],
  ['a field result', `${R('page ')}${FIELD(R('12'))}${R(' end')}`, 'page 12 end', 'page 13 end'],
  ['the start of a paragraph that starts with a field', `${FIELD(R('1'))}${R(' end')}`, '1 end', 'x1 end'],
  ['the border between two runs of one field result', `${FIELD(`${R('ab')}${R('cd')}`)}`, 'abcd', 'abXcd'],
  ['a removal that runs from plain text into a field', `${R('page ')}${FIELD(R('12'))}`, 'page 12', 'pag'],
  ['a w:fldSimple', `${R('on ')}<w:fldSimple w:instr=" DATE ">${R('1 May')}</w:fldSimple>`, 'on 1 May', 'on 2 May'],
  ['a form box (FORMTEXT)', `${R('name ')}${FC('begin', '<w:ffData><w:textInput/></w:ffData>')}${INSTR('FORMTEXT')}${FC('separate')}${R('Ann')}${FC('end')}`, 'name Ann', 'name Bob'],
  ['text kept in an AlternateContent', `${R('hi ')}<mc:AlternateContent><mc:Choice Requires="wps">${R('ten')}</mc:Choice></mc:AlternateContent>`, 'hi ten', 'hi six'],
  ['a ruby base', `<w:r><w:ruby><w:rt>${R('r')}</w:rt><w:rubyBase>${R('base')}</w:rubyBase></w:ruby></w:r>`, 'rbase', 'rbasf'],
  ['a customXml element', `<w:customXml w:element="a">${R('abc')}</w:customXml>`, 'abc', 'abd'],
  ['a container nothing knows', `<w:r><w:pict><w:new>${R('abc')}</w:new></w:pict></w:r>`, 'abc', 'abd'],
  ['a wrapper sdt inside a w:fldSimple', `<w:fldSimple w:instr="x">${SDT('<w:richText/>', R('abc'))}</w:fldSimple>`, 'abc', 'abd'],
  ['a field that never ends', `${R('a ')}${FC('begin')}${R('bc')}`, 'a bc', 'a bd'],
  ['text before a field end with no begin', `${R('ab')}${FC('end')}${R('cd')}`, 'abcd', 'aXcd'],
  ['a fldChar of an unknown type', `${R('ab')}${FC('odd')}${R('cd')}`, 'abcd', 'aXcd'],
  ['an empty field result at the only place to write', `${FIELD('<w:r><w:t></w:t></w:r>')}`, '', 'x'],
  ...Object.entries(FORMS).map(([n, pr]) => [`a content control with ${n}`, `${R('a ')}${SDT(pr, R('val'))}`, 'a val', 'a vax']),
  ['a form control inside a wrapper control', SDT('<w:richText/>', SDT('<w:date/>', R('May'))), 'May', 'June'],
  ['a wrapper control inside a form control', SDT('<w:date/>', SDT('<w:richText/>', R('May'))), 'May', 'June'],
];
for (const [name, inner, was, next] of TOUCHED) {
  test(`refuse: replace that touches ${name}`, () => {
    const { file } = sandbox(miniDocx(`${P(inner)}${P(R('tail'))}`));
    const doc = bo.open(file, A);
    assert.equal(paragraphs(docXml(file))[0].text, was);
    refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[0].id, text: next }, A), SPECIAL);
  });
}

test('refuse: replace of a paragraph inside a field that spans paragraphs, or inside a form content control', () => {
  const toc = `${P(`${FC('begin')}${INSTR('TOC')}${FC('separate')}${R('Contents one')}`)}${P(R('Contents two'))}${P(`${R('last')}${FC('end')}`)}`;
  const body = `${toc}${SDT('<w:date/>', P(R('May')))}<w:tbl><w:tr>${SDT('<w:lock w:val="contentLocked"/>', `<w:tc>${P(R('locked cell'))}</w:tc>`)}</w:tr></w:tbl>${P(R('tail'))}`;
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
  const body = `${P(R('before'))}${P(`${FC('begin')}${INSTR('TOC')}${FC('separate')}${R('one')}`)}${P(R('two'))}${P(`${R('three')}${FC('end')}`)}${P(`${R('whole ')}${FIELD(R('1'))}`)}`;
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
  const two = `${P(FC('begin'))}${P(`${FC('end')}${FC('begin')}`)}${P(FC('end'))}${P(`${R('stray')}${FC('end')}`)}${P(`${R('open')}${FC('begin')}`)}${P(R('after'))}`;
  const { file } = sandbox(miniDocx(two));
  const doc = bo.open(file, A);
  for (const i of [0, 1, 2, 3, 4, 5]) refused(file, () => bo.edit(doc, { op: 'delete', chunk: doc.ids[i].id }, A), DELETE_LOCKED);
  refused(file, () => bo.edit(doc, { op: 'insertAfter', chunk: doc.ids[4].id, text: 'x' }, A), INSERT_LOCKED);
  refused(file, () => bo.edit(doc, { op: 'insertAfter', chunk: doc.ids[5].id, text: 'x' }, A), INSERT_LOCKED);
});

test('insert and delete in a form content control around whole paragraphs; a wrapper one is editable', () => {
  const body = `${P(R('a'))}${SDT(FORMS['a docPart gallery'], `${P(R('one'))}${P(R('two'))}`)}${SDT('<w:id w:val="1"/><w:tag w:val="goog_rdk_0"/>', P(R('wrapped')))}`;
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
  'many field ends and texts': rep(`${R('a')}${FC('end')}`, N),
  'many fields nested': rep(FC('begin'), N) + rep(FC('end'), N),
  'deeply nested content controls': rep('<w:sdt><w:sdtContent>', N) + R('a') + rep('</w:sdtContent></w:sdt>', N),
  'deeply nested hyperlinks, then many texts': rep('<w:hyperlink>', N) + rep(R('a'), N) + rep('</w:hyperlink>', N),
  'many open tags, then many close tags that match none': rep('<w:a>', N) + rep('</w:b>', N),
  'many tabs in moveFrom that never closes': rep('<w:moveFrom >', N) + R('a'),
  'many moveFrom ranges': rep('<w:moveFrom></w:moveFrom>', N) + rep(R('a'), N),
  'deeply nested moveFrom': rep('<w:moveFrom>', N) + R('a') + rep('</w:moveFrom>', N),
};
for (const [name, inner] of Object.entries(HOSTILE_SPECIAL)) {
  test(`refuse: hostile xml, ${name}, is edited or refused in linear time`, () => {
    const xml = bodyXml(`${P(inner)}${P(R('z'))}`);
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
