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
    const ms = cpuMs(() => { try { insertAfter(xml, p, 'x'); } catch (e) { assert.match(e.message, /broken markup/); } });
    assert.ok(ms < BUDGET_MS, `took ${ms.toFixed(0)} ms CPU`);
  });
}
