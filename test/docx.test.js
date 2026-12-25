// The XML layer: numeric entities survive an edit nearby, and the table-cell delete guard reads structure, not a window of text.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import * as docx from '../src/docx.js';
import * as bo from '../src/index.js';
import fs from 'node:fs';
import { A, FC, T, bodyXml, docXml, fixture, logLines, miniDocx, refused, sandbox, sha, snap } from './helpers.js';

const { paragraphs, replaceText, deleteParagraph, insertAfter } = docx;

const run = (t) => `<w:r><w:t>${t}</w:t></w:r>`;
const ps = (inner) => { const xml = bodyXml(inner); return { xml, paras: paragraphs(xml) }; };

test('entities: editing a word next to numeric entities keeps every entity as it was written', () => {
  const first = 'Fish &#38; Chips &#8212; &#x24;5 and &amp; &#128512; end';
  const second = ' more words here';
  const { xml, paras } = ps(`<w:p>${run(first)}${run(second)}</w:p>`);
  const old = paras[0].text;
  assert.equal(old, 'Fish & Chips — $5 and & \u{1F600} end more words here');
  // a change in the SECOND run: the first run is byte-identical
  const a = replaceText(xml, paras[0], old.replace('more', 'MORE'));
  assert.ok(a.includes(run(first)), 'the untouched run was re-encoded');
  assert.equal(paragraphs(a)[0].text, old.replace('more', 'MORE'));
  // a change in the SAME run as the entities, after them and before them
  const b = replaceText(xml, paras[0], old.replace('end', 'finish'));
  for (const e of ['&#38;', '&#8212;', '&#x24;', '&amp;', '&#128512;']) assert.ok(b.includes(e), `${e} lost`);
  assert.equal(paragraphs(b)[0].text, old.replace('end', 'finish'));
  const c = replaceText(xml, paras[0], old.replace('Fish', 'Bread'));
  for (const e of ['&#38;', '&#8212;', '&#x24;', '&amp;', '&#128512;']) assert.ok(c.includes(e), `${e} lost`);
  assert.equal(paragraphs(c)[0].text, old.replace('Fish', 'Bread'));
});

test('entities: changing an entity-written character itself, including one that shares a surrogate with its replacement', () => {
  const { xml, paras } = ps(`<w:p>${run('a &#8212; b &#128512; c')}</w:p>`);
  const old = paras[0].text;
  const dash = replaceText(xml, paras[0], old.replace('—', '-'));
  assert.equal(paragraphs(dash)[0].text, 'a - b \u{1F600} c');
  assert.ok(dash.includes('&#128512;'));
  const emoji = replaceText(xml, paras[0], old.replace('\u{1F600}', '\u{1F601}')); // same high surrogate
  assert.equal(paragraphs(emoji)[0].text, 'a — b \u{1F601} c');
  assert.ok(emoji.includes('&#8212;'));
  assert.ok(!/[\uD800-\uDBFF](?![\uDC00-\uDFFF])/.test(emoji), 'a lone surrogate was written');
});

test('new text: characters XML cannot hold are refused', () => {
  const { xml, paras } = ps(`<w:p>${run('hello')}</w:p>`);
  for (const bad of ['a\u0000b', 'a\u0008b', 'a\u001Fb', 'a￾b', 'lone \uD83D high', 'lone \uDE00 low']) {
    assert.throws(() => replaceText(xml, paras[0], bad), /character XML cannot hold/, JSON.stringify(bad));
  }
  assert.throws(() => replaceText(xml, paras[0], 'a\rb'), /new text has a line break/);
  assert.throws(() => replaceText(xml, paras[0], /** @type {any} */ (42)), /must be a string/);
  assert.equal(paragraphs(replaceText(xml, paras[0], 'ok \u{1F600} <&>'))[0].text, 'ok \u{1F600} <&>');
});

const del = (inner, text) => { const { xml, paras } = ps(inner); return () => deleteParagraph(xml, paras.find((p) => p.text === text)); };
const BIG_TCPR = `<w:tcPr>${'<w:tcW w:w="1" w:type="dxa"/>'.repeat(200)}</w:tcPr>`; // about 6000 characters

test('table cell guard: the only paragraph is refused even behind a huge <w:tcPr> (no text lookback)', () => {
  assert.ok(BIG_TCPR.length > 5000);
  const cell = (inner) => `<w:tbl><w:tr><w:tc>${BIG_TCPR}${inner}</w:tc></w:tr></w:tbl>`;
  assert.throws(del(cell('<w:p>' + run('only') + '</w:p>'), 'only'), /last paragraph in a table cell/);
  // two paragraphs: the second may go, the first is then the only one
  const two = cell(`<w:p>${run('one')}</w:p><w:p>${run('two')}</w:p>`);
  const { xml, paras } = ps(two);
  const gone = deleteParagraph(xml, paras[1]);
  assert.deepEqual(paragraphs(gone).map((p) => p.text), ['one']);
  assert.throws(() => deleteParagraph(gone, paragraphs(gone)[0]), /last paragraph in a table cell/);
  // the first of two may go
  assert.deepEqual(paragraphs(deleteParagraph(xml, paras[0])).map((p) => p.text), ['two']);
});

test('table cell guard: a cell must keep a paragraph at its end (after a nested table too)', () => {
  const nested = '<w:tbl><w:tr><w:tc><w:p>' + run('inner') + '</w:p></w:tc></w:tr></w:tbl>';
  // [table, p]: the paragraph is the only one but also the closing one
  assert.throws(del(`<w:tbl><w:tr><w:tc>${BIG_TCPR}${nested}<w:p>${run('closing')}</w:p></w:tc></w:tr></w:tbl>`, 'closing'), /last paragraph in a table cell/);
  // [p, table, p]: the closing one stays, the first may go
  const three = `<w:tbl><w:tr><w:tc><w:p>${run('head')}</w:p>${nested}<w:p>${run('tail')}</w:p></w:tc></w:tr></w:tbl>`;
  assert.throws(del(three, 'tail'), /last paragraph in a table cell/);
  assert.throws(del(three, 'inner'), /last paragraph in a table cell/);
  assert.doesNotThrow(del(three, 'head'));
});

test('table cell guard: paragraphs outside any cell, and one cell next to another, are not affected', () => {
  const inner = `<w:p>${run('before')}</w:p><w:tbl><w:tr><w:tc><w:p>${run('c1')}</w:p></w:tc><w:tc><w:p>${run('c2a')}</w:p><w:p>${run('c2b')}</w:p></w:tc></w:tr></w:tbl><w:p>${run('after')}</w:p>`;
  assert.doesNotThrow(del(inner, 'before'));
  assert.doesNotThrow(del(inner, 'after'));
  assert.doesNotThrow(del(inner, 'c2b'));
  assert.throws(del(inner, 'c1'), /last paragraph in a table cell/);
});

test('text box holding a table: the outer paragraph is not a leaf, its text leaves out the cell, the cell paragraph is its own chunk', () => {
  const { xml, paras } = ps(`<w:p>${run('outer')}<w:tbl><w:tr><w:tc><w:p>${run('cell')}</w:p></w:tc></w:tr></w:tbl></w:p>`);
  assert.equal(paras.length, 2);
  assert.deepEqual([paras[0].leaf, paras[0].text], [false, 'outer']);
  assert.deepEqual([paras[1].leaf, paras[1].text], [true, 'cell']);
  assert.throws(() => replaceText(xml, paras[0], 'changed'), /text box: edit refused/);
  assert.equal(paragraphs(replaceText(xml, paras[1], 'edited'))[1].text, 'edited');
});

test('text box guard: a box must keep a paragraph at its end, by the same rule as a table cell', () => {
  const box = (inner) => `<w:p>${run('host')}<w:r><w:pict><w:txbxContent>${inner}</w:txbxContent></w:pict></w:r></w:p>`;
  const p = (t) => `<w:p>${run(t)}</w:p>`;
  const tbl = `<w:tbl><w:tr><w:tc>${p('cell')}</w:tc></w:tr></w:tbl>`;
  assert.throws(del(box(p('only')), 'only'), /last paragraph in a text box/);
  // two paragraphs: either may go, then the other stays
  assert.doesNotThrow(del(box(p('one') + p('two')), 'one'));
  const { xml, paras } = ps(box(p('one') + p('two')));
  const gone = deleteParagraph(xml, paras[2]);
  assert.throws(() => deleteParagraph(gone, paragraphs(gone)[1]), /last paragraph in a text box/);
  // [table, p]: the closing paragraph stays; [p, table, p]: the first may go
  assert.throws(del(box(tbl + p('closing')), 'closing'), /last paragraph in a text box/);
  assert.doesNotThrow(del(box(p('head') + tbl + p('tail')), 'head'));
  assert.throws(del(box(p('head') + tbl + p('tail')), 'tail'), /last paragraph in a text box/);
  // the cell inside a box is still guarded as a cell; a box inside a cell as a box
  assert.throws(del(box(tbl + p('closing')), 'cell'), /last paragraph in a table cell/);
  assert.throws(del(`<w:tbl><w:tr><w:tc>${box(p('in'))}</w:tc></w:tr></w:tbl>`, 'in'), /last paragraph in a text box/);
  // a paragraph after the box, and a self-closed box, are not affected
  assert.doesNotThrow(del(box(p('only')) + p('after'), 'after'));
  assert.doesNotThrow(del(`<w:p><w:r><w:txbxContent/></w:r></w:p>${p('next')}`, 'next'));
});

const BY = 'w:author="someone" w:date="2026-01-01T00:00:00Z"';
const LOOK = '<w:pStyle w:val="Quote"/><w:jc w:val="center"/>';
const MARKS = ['ins', 'del', 'moveFrom', 'moveTo'].map((n, k) => `<w:${n} w:id="${k + 1}" ${BY}/>`);
// [name, the reference paragraph's <w:pPr> content, what the new paragraph's <w:pPr> must hold]
const COPIES = [
  ['a self-closed section break', `${LOOK}<w:sectPr/>`, LOOK],
  ['a self-closed section break with an attribute', `${LOOK}<w:sectPr w:rsidR="00A1"/>`, LOOK],
  ['a section break', `${LOOK}<w:sectPr><w:pgSz w:w="1"/></w:sectPr>`, LOOK],
];
for (const [name, has, copied] of COPIES) {
  test(`insert next to ${name}: the look is copied, the section break is not`, () => {
    const ref = `<w:p><w:pPr>${has}</w:pPr>${run('ref')}</w:p>`;
    const added = `<w:p><w:pPr>${copied}</w:pPr><w:r><w:t xml:space="preserve">New</w:t></w:r></w:p>`;
    const tail = `<w:p>${run('tail')}</w:p>`;
    for (const [op, body] of [['insertAfter', ref + added + tail], ['insertBefore', added + ref + tail]]) {
      const { file } = sandbox(miniDocx(ref + tail));
      const doc = bo.open(file, A);
      bo.edit(doc, { op, chunk: doc.ids[0].id, text: 'New' }, A);
      assert.equal(docXml(file), bodyXml(body), op); // exact: nested right, and the reference paragraph byte for byte
      assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
    }
  });
}

// An insert beside a tracked change once wrote broken XML. Such a document now takes no edit at all (D33).
const TRACKED_MARKS = [
  ['a tracked paragraph format change (pPrChange)', `${LOOK}<w:pPrChange w:id="1" ${BY}><w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange>`],
  ['a section break with a tracked change (sectPrChange)', `${LOOK}<w:sectPr><w:pgSz w:w="1"/><w:sectPrChange w:id="1" ${BY}><w:sectPr><w:pgSz w:w="2"/></w:sectPr></w:sectPrChange></w:sectPr>`],
  ['a tracked run format change on the paragraph mark (rPrChange)', `${LOOK}<w:rPr><w:b/><w:rPrChange w:id="1" ${BY}><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr>`],
  ['inserted, deleted and moved paragraph marks', `${LOOK}<w:rPr>${MARKS.join('')}<w:b/></w:rPr>`],
  ['tracked numbering', `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/><w:numberingChange w:id="1" ${BY}/><w:ins w:id="2" ${BY}/></w:numPr>`],
];
for (const [name, has] of TRACKED_MARKS) {
  test(`insert next to ${name} is refused`, () => {
    const { file } = sandbox(miniDocx(`<w:p><w:pPr>${has}</w:pPr>${run('ref')}</w:p><w:p>${run('tail')}</w:p>`));
    const doc = bo.open(file, A);
    for (const op of ['insertAfter', 'insertBefore']) {
      refused(file, () => bo.edit(doc, { op, chunk: doc.ids[0].id, text: 'New' }, A), /tracked changes that are not accepted or rejected/);
    }
  });
}

test('insert next to a paragraph whose <w:pPr> never closes copies no properties, and none of its body', () => {
  for (const broken of [
    `<w:p><w:pPr><w:jc w:val="center"/>${run('secret')}</w:p>`,
    `<w:p><w:pPr><w:rPr></w:rPr>${run('secret')}</w:p>`,
  ]) {
    const xml = bodyXml(broken);
    const out = insertAfter(xml, paragraphs(xml)[0], 'New');
    assert.equal(out, bodyXml(`${broken}<w:p><w:r><w:t xml:space="preserve">New</w:t></w:r></w:p>`));
  }
});

// The safety net: tags and attribute names only, not XML validation.
const SOUND = [
  ['a comment holding tags', '<a><!-- </b> <c> --></a>'],
  ['CDATA holding tags', '<a><![CDATA[</b> <c> ]] ]]></a>'],
  ['a processing instruction', '<?xml version="1.0" encoding="UTF-8"?><?pi </b> > ?><a/>'],
  ['a doctype with an internal subset', '<!DOCTYPE a [ <!ENTITY e "]> </x>"> <!-- ]> <x> --> <?p ]> ?> <!ELEMENT a (#PCDATA)> ]><a></a>'],
  ['a doctype without one', '<!DOCTYPE a SYSTEM "x>y.dtd"><a></a>'],
  ['self-closed tags', '<a><b/><c x="1" /></a>'],
  ['> inside quoted attribute values', `<a x="1>2" y='/>' z="'>" w='say "x>"'><b q='"/>'></b></a>`],
  ['any namespace prefix', '<w:a><mc:b><w14:c-d.e></w14:c-d.e></mc:b ></w:a\n>'],
  ['text with > in it', '<a>1 > 0</a>'],
  ['attribute values that look like attributes', `<a x="x='1' x='2'" y='x="3"' z="a=b" w=">"/>`],
  ['one local name under two prefixes, or in two cases', '<a xmlns:p="u" xmlns:q="u" p:n="1" q:n="2" n="3" N="4"/>'],
  ['the same names on different tags', '<a x="1"><b x="1"/><b x="1"></b></a>'],
  ['space around = and before the end', `<a x = "1"\n\ty\r=\n'2' ></a >`],
];
const UNSOUND = [
  ['mismatched close tags', '<a><b></a></b>'],
  ['another prefix on the close tag', '<w:a></a>'],
  ['an unclosed tag', '<a><b></b>'],
  ['an extra close tag', '<a></a></a>'],
  ['a tag with no end', '<a></a'],
  ['an attribute value with no end', '<a x="></a>'],
  ['a comment with no end', '<a></a><!-- x'],
  ['CDATA with no end', '<a><![CDATA[</a>'],
  ['a processing instruction with no end', '<a></a><?pi'],
  ['a doctype with no end', '<!DOCTYPE a ['],
  ['a bare <', '<a> 1 < 2 </a>'],
  ['a raw < in a value, double quotes', '<a x="1<2"></a>'],
  ['a raw < in a value, single quotes', "<a x='</a>'></a>"],
  ['an attribute twice, double quotes', '<a x="1" x="2"></a>'],
  ['an attribute twice, mixed quotes', `<a x='1' y="2" x="1"/>`],
  ['a prefixed attribute twice', `<a><w:t xml:space="preserve" xml:space = 'preserve'>a</w:t></a>`],
  ['attributes with no space between', '<a x="1"y="2"/>'],
  ['an unquoted value', '<a x=1/>'],
  ['a name with no value', '<a x></a>'],
  ['a quoted string with no name', '<a "1"></a>'],
  ['an attribute on a close tag', '<a></a x="1">'],
  ['a close tag that is also self-closed', '<a></a/>'],
  ['a space inside />', '<a / >'],
];
test('soundTags: accepts every construct that may hold angle brackets or look like a repeated attribute', () => {
  for (const [name, xml] of SOUND) assert.equal(docx.soundTags(xml), true, name);
});
test('soundTags: refuses mismatched, unclosed, extra and broken tags, and broken or repeated attributes', () => {
  for (const [name, xml] of UNSOUND) assert.equal(docx.soundTags(xml), false, name);
});

// An edit that leaves a space at the edge of a run: the <w:t> ends with exactly one xml:space, saying preserve.
const SPACE = [
  ['', ' xml:space="preserve"'],
  [' xml:space="preserve"'], [" xml:space='preserve'"], [' xml:space = "preserve"'], [" xml:space\n=\t'preserve'"],
  [' xml:space="default"', ' xml:space="preserve"'], [" xml:space='default'", ' xml:space="preserve"'],
  [' xml:space = "default"', ' xml:space = "preserve"'], [' xml:space=""', ' xml:space="preserve"'],
  [' a:space="preserve"', ' xml:space="preserve" a:space="preserve"'],
  [` a="xml:space='default'"`, ` xml:space="preserve" a="xml:space='default'"`],
  [` a='xml:space="preserve"' xml:space='default'`, ` a='xml:space="preserve"' xml:space="preserve"`],
];
test('replace: a <w:t> that needs xml:space ends with exactly one, saying preserve', () => {
  const body = (attrs, text) => `<w:p><w:r><w:t${attrs}>${text}</w:t></w:r></w:p>`;
  for (const [before, after = before] of SPACE) {
    const { file } = sandbox(miniDocx(body(before, 'old')));
    const doc = bo.open(file, A);
    bo.edit(doc, { op: 'replace', chunk: doc.ids[0].id, text: 'new ' }, A);
    assert.equal(docXml(file), bodyXml(body(after, 'new ')), before);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] }, before);
  }
});
test('replace: a <w:t> that needs no xml:space keeps its tag as written', () => {
  const xml = bodyXml(`<w:p><w:r><w:t xml:space='default'>old</w:t></w:r></w:p>`);
  assert.equal(docx.replaceText(xml, docx.paragraphs(xml)[0], 'new'), xml.replace('>old<', '>new<'));
});

// D32: words around a special piece stay editable, and the new characters land in the plain run on the right side.
const FIELD = `${FC('begin')}<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>${FC('separate')}${T('7')}${FC('end')}`;
const SIMPLE = `<w:fldSimple w:instr=" PAGE ">${T('7')}</w:fldSimple>`;
const EMOJI = '<w:r><w:rPr><mc:AlternateContent><mc:Choice Requires="w16se"><w:rFonts w:hint="eastAsia"/></mc:Choice><mc:Fallback><w:rFonts w:eastAsia="Segoe UI Emoji"/></mc:Fallback></mc:AlternateContent></w:rPr>'
  + '<mc:AlternateContent><mc:Choice Requires="w16se"><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F60A"/></mc:Choice><mc:Fallback><w:t>\u{1F60A}</w:t></mc:Fallback></mc:AlternateContent></w:r>';
const DATE = `<w:sdt><w:sdtPr><w:date/></w:sdtPr><w:sdtContent>${T('7')}</w:sdtContent></w:sdt>`;

const edited = (inner, next) => { const { xml, paras } = ps(`<w:p>${inner}</w:p>`); return replaceText(xml, paras[0], next); };
const same = (inner, next, expected) => assert.equal(edited(inner, next), bodyXml(`<w:p>${expected}</w:p>`), next);

for (const [name, piece, shown] of [['a complex field', FIELD, '7'], ['a w:fldSimple', SIMPLE, '7'], ['a Word emoji', EMOJI, '\u{1F60A}'], ['a date control', DATE, '7']]) {
  test(`replace: words before, after and between ${name} are editable, the piece byte for byte`, () => {
    const inner = `${T('see ')}${piece}${T(' here')}`;
    same(inner, `look ${shown} here`, `${T('look ')}${piece}${T(' here')}`);
    same(inner, `see ${shown} there`, `${T('see ')}${piece}${T(' there')}`);
    // on the border: before the piece the new characters end the left run, after it they start the right run
    same(inner, `see now ${shown} here`, `${T('see now ')}${piece}${T(' here')}`);
    same(inner, `see ${shown}! here`, `${T('see ')}${piece}${T('! here')}`);
    same(inner, `see ${shown}`, `${T('see ')}${piece}${T('')}`); // an emptied run stays
    const two = `${piece}${T(' and ')}${piece}`;
    same(two, `${shown} or ${shown}`, `${piece}${T(' or ')}${piece}`);
  });
}

test('replace: a wrapper content control is editable (Google Docs exports wrap ordinary text in one)', () => {
  for (const pr of ['', '<w:rPr><w:b/></w:rPr>', '<w:id w:val="-1"/><w:tag w:val="goog_rdk_0"/>', '<w:alias w:val="x"/><w:richText/>']) {
    const sdt = (t) => `<w:sdt><w:sdtPr>${pr}</w:sdtPr><w:sdtEndPr/><w:sdtContent>${T(t)}</w:sdtContent></w:sdt>`;
    same(`${T('a ')}${sdt('old')}`, 'a new', `${T('a ')}${sdt('new')}`);
    const xml = bodyXml(`<w:sdt><w:sdtPr>${pr}</w:sdtPr><w:sdtContent><w:p>${T('old')}</w:p></w:sdtContent></w:sdt>`);
    assert.equal(replaceText(xml, paragraphs(xml)[0], 'new'), xml.replace('>old<', '>new<'), pr);
  }
});

test('replace: bold, hyperlink, smart tag, table and list text are as editable as before', () => {
  const link = (t) => `<w:hyperlink r:id="rId1">${T(t, '<w:rPr><w:b/></w:rPr>')}</w:hyperlink>`;
  const smart = (t) => `<w:smartTag w:element="place"><w:smartTagPr><w:attr w:name="a" w:val="b"/></w:smartTagPr>${T(t)}</w:smartTag>`;
  same(`${T('go to ')}${link('the site')}`, 'go to our site', `${T('go to ')}${link('our site')}`);
  same(`${link('the site')}${T(' now')}`, 'the sites now', `${link('the site')}${T('s now')}`); // a border goes to the run that starts there, as before
  same(`${T('in ')}${smart('Paris')}`, 'in Rome', `${T('in ')}${smart('Rome')}`);
  same(T('bold', '<w:rPr><w:b/></w:rPr>'), 'bolder', T('bolder', '<w:rPr><w:b/></w:rPr>'));
  const item = (t) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${T(t)}</w:p>`;
  const xml = bodyXml(`${item('item')}<w:tbl><w:tr><w:tc><w:p>${T('cell')}</w:p></w:tc></w:tr></w:tbl>`);
  assert.equal(replaceText(xml, paragraphs(xml)[0], 'items'), xml.replace('>item<', '>items<'));
  assert.equal(replaceText(xml, paragraphs(xml)[1], 'cells'), xml.replace('>cell<', '>cells<'));
});

// Several changes in one paragraph: each is written on its own, unchanged words keep their run and spelling.
const RED = '<w:rPr><w:color w:val="FF0000"/></w:rPr>';
const BIG = '<w:rPr><w:sz w:val="36"/></w:rPr>';
const BOLD = '<w:rPr><w:b/></w:rPr>';

test('two changes: the colour and size of the words between and around them stay', () => {
  const inner = (a, b) => `${T(`The quick ${a} fox `)}${T('jumps over ', RED)}${T('the lazy ', BIG)}${T(`${b} today.`)}`;
  same(inner('brown', 'dog'), 'The quick red fox jumps over the lazy cat today.', inner('red', 'cat'));
});

test('three and more changes, a different look every few words', () => {
  const inner = (a, b, c, d) => `${T(`${a} one `)}${T(`two ${b} `, RED)}${T('three ', BIG)}${T(`${c} four`, BOLD)}${T(` five ${d}.`)}`;
  same(inner('aaa', 'bbb', 'ccc', 'ddd'), 'xx one two yyyy three z four five w.', inner('xx', 'yyyy', 'z', 'w'));
});

test('a real file: two changes in the first fixture leave the coloured and the larger words alone', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const before = docXml(file);
  const [hit] = bo.find(doc, 'The quick brown fox');
  bo.edit(doc, { op: 'replace', chunk: hit.chunk, text: 'The quick red fox jumps over the lazy cat today.' }, A);
  const runs = (xml) => xml.match(/<w:r>(?:(?!<\/w:r>).)*(?:jumps over|the lazy)(?:(?!<\/w:r>).)*<\/w:r>/gs);
  assert.equal(runs(before).length, 2);
  assert.deepEqual(runs(docXml(file)), runs(before));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

// New words beside a tab, line break or hyphen: a new <w:t> in that one's run.
const TAB = '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:tab/></w:r>';
const W = (t) => `<w:t xml:space="preserve">${t}</w:t>`;
const U = '<w:rPr><w:u w:val="single"/></w:rPr>';

test('blank after a tab: the words go right after it, in its run', () => {
  same(`${T('Name:')}${TAB}`, 'Name:\tAnn', `${T('Name:')}<w:r>${U}<w:tab/>${W('Ann')}</w:r>`);
  same('<w:r><w:t>Name:</w:t><w:tab/></w:r>', 'Name:\tAnn & co', `<w:r><w:t>Name:</w:t><w:tab/>${W('Ann &amp; co')}</w:r>`);
});

test('words before a leading tab, between two tabs, and beside a line break or non-breaking hyphen', () => {
  same(`${TAB}${T('x')}`, 'a\tx', `<w:r>${U}${W('a')}<w:tab/></w:r>${T('x')}`);
  same('<w:r><w:tab/><w:tab/></w:r>', '\tmid\t', `<w:r><w:tab/>${W('mid')}<w:tab/></w:r>`);
  same('<w:r><w:br/></w:r>', 'up\ndown', `<w:r>${W('up')}<w:br/>${W('down')}</w:r>`);
  same(`${T('a')}<w:r><w:br/></w:r>`, 'a\nb', `${T('a')}<w:r><w:br/>${W('b')}</w:r>`);
  same('<w:r><w:noBreakHyphen/></w:r>', 'e-mail', `<w:r>${W('e')}<w:noBreakHyphen/>${W('mail')}</w:r>`);
  // the left tab is inside a date control: the plain one on the right takes the words
  const date = '<w:sdt><w:sdtPr><w:date/></w:sdtPr><w:sdtContent><w:r><w:tab/></w:r></w:sdtContent></w:sdt>';
  same(`${date}<w:r><w:tab/></w:r>`, '\tx\t', `${date}<w:r>${W('x')}<w:tab/></w:r>`);
});

test('two blanks in one paragraph, and a blank after a line break', () => {
  const br = '<w:r><w:br/></w:r>';
  same(`${T('Name:')}${TAB}${br}${T('Date:')}${TAB}`, 'Name:\tAnn\nDate:\tMay', `${T('Name:')}<w:r>${U}<w:tab/>${W('Ann')}</w:r>${br}${T('Date:')}<w:r>${U}<w:tab/>${W('May')}</w:r>`);
  // where a <w:t> does border the spot (the next label starts right after the tab), the words join that run, as before
  same(`${TAB}${T('Date:')}`, '\tAnn Date:', `${TAB}${T('Ann Date:')}`);
  same(`${T('Sign:')}<w:r><w:br/></w:r>`, 'Sign:\nAnn', `${T('Sign:')}<w:r><w:br/>${W('Ann')}</w:r>`);
});

test('beside a tab inside a field, a form control or AlternateContent: refused', () => {
  const sdt = '<w:sdt><w:sdtPr><w:date/></w:sdtPr><w:sdtContent><w:r><w:tab/></w:r></w:sdtContent></w:sdt>';
  const field = `${FC('begin')}${FC('separate')}<w:r><w:tab/></w:r>${FC('end')}`;
  const alt = '<w:r><mc:AlternateContent><mc:Choice><w:tab/></mc:Choice></mc:AlternateContent></w:r>';
  for (const inner of [sdt, field, alt]) assert.throws(() => edited(inner, '\tx'), /special form|not text/, inner);
});

test('a mark between two tabs: new words have no side; a mark beside one tab: they stay on the tab side', () => {
  const sym = '<w:r><w:sym w:char="F0FE"/></w:r>';
  const tab = '<w:r><w:tab/></w:r>';
  assert.throws(() => edited(`${tab}${sym}${tab}`, '\tx\t'), /not text/);
  same(`${sym}${tab}`, 'x\t', `${sym}<w:r>${W('x')}<w:tab/></w:r>`);
  same(`${tab}${sym}`, '\tx', `<w:r><w:tab/>${W('x')}</w:r>${sym}`);
});

for (const [name, piece, shown] of [['a field', FIELD, '7'], ['a date control', DATE, '7'], ['a Word emoji', EMOJI, '\u{1F60A}'], ['a footnote mark', '<w:r><w:footnoteReference w:id="2"/></w:r>', '']]) {
  test(`two changes with ${name} between them: both written, the piece byte for byte`, () => {
    same(`${T('old ')}${piece}${T(' end')}`, `new ${shown} stop`, `${T('new ')}${piece}${T(' stop')}`);
  });
}

test('one allowed and one refused change in the same replace: nothing is written', () => {
  const body = `<w:p>${T('see ')}${DATE}${T(' here')}</w:p>`;
  const { file } = sandbox(miniDocx(body));
  const doc = bo.open(file, A);
  refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[0].id, text: 'look 8 here' }, A), /special form/);
});

test('numeric entities outside the changes stay as written, between two changes too', () => {
  same(run('one &#8212; &#x24;5 two &#38; three'), 'ONE — $5 two & THREE', `<w:r><w:t>ONE &#8212; &#x24;5 two &#38; THREE</w:t></w:r>`);
});

test('repeated words: a change that would hit a field takes the plain copy instead', () => {
  const field = `${FC('begin')}${FC('separate')}${T('7 ')}${FC('end')}`;
  same(`${T('7 ')}${field}${T('end')}`, '7 end', `${T('')}${field}${T('end')}`);
  same(`${field}${T('7 end')}`, '7 end', `${field}${T('end')}`);
});

test('chance spaces never outweigh a word that stayed; a rewritten sentence keeps the look of the words it kept', () => {
  same(`${T('aa bb ')}${T('KEEP', RED)}`, 'KEEP cc dd', `${T('')}${T('KEEP cc dd', RED)}`);
  // words added right where a run starts join that run, as they always have: "file " in front of the bold "the"
  same(`${T('Send ')}${T('the', BOLD)}${T(' old report now')}`, 'Please file the new invoice', `${T('Please ')}${T('file the', BOLD)}${T(' new invoice')}`);
});

test('a moved word is two changes; Chinese text is compared character by character', () => {
  same(`${T('keep ')}${T('old ', RED)}${T('keep')}`, 'new keep old keep', `${T('new keep ')}${T('old ', RED)}${T('keep')}`);
  same(`${T('我们', RED)}${T('喜欢', BIG)}${T('咖啡')}`, '他们喜欢喝茶', `${T('他们', RED)}${T('喜欢', BIG)}${T('喝茶')}`);
});

test('a very long paragraph: compared word by word up to about 6000 words, past that one change that still reads as asked', () => {
  const long = (n) => {
    const words = Array.from({ length: n }, (_, i) => `w${i}`).join(' ');
    const xml = bodyXml(`<w:p>${T(words)}${T(' tail', RED)}${T(' end')}</w:p>`);
    const next = `X ${words} tail Y`;
    const out = replaceText(xml, paragraphs(xml)[0], next);
    assert.equal(paragraphs(out)[0].text, next);
    assert.ok(docx.soundTags(out));
    return out;
  };
  assert.ok(long(4000).includes(T(' tail', RED)), 'the words between two changes kept their run');
  assert.ok(!long(7000).includes(T(' tail', RED)), 'too big for lcs: the whole middle was rewritten');
});

// Generated: random runs, looks, tabs, breaks, entities and emoji, random word edits. Fixed seed.
test('generated: any word edits read as asked, and unchanged words keep their run properties', () => {
  let seed = 20261223;
  const rnd = (n) => { seed = (seed * 48271) % 2147483647; return seed % n; };
  const pick = (list) => list[rnd(list.length)];
  const WORDS = ['alpha', 'be', 'gamma', 'the', 'a', 'x', 'Fish&Chips', '5<6', 'é', '\u{1F600}', '—', 'end.'];
  const spell = (s) => [...s].map((c) => (c === '&' ? '&amp;' : c === '<' ? '&lt;' : c.codePointAt(0) > 127 && rnd(2) ? `&#x${c.codePointAt(0).toString(16)};` : c)).join('');
  const word = () => `W${rnd(1e6)}`; // a new word, never one of WORDS
  let checked = 0;
  for (let round = 0; round < 400; round += 1) {
    // tokens: [text, the run it sits in]; every run has its own look
    /** @type {[string, number][]} */ const tokens = [];
    let inner = '';
    const runs = 1 + rnd(8);
    for (let r = 0; r < runs; r += 1) {
      let body = '';
      for (let k = 1 + rnd(4); k > 0; k -= 1) {
        const fixed = rnd(8);
        if (fixed < 2) { tokens.push([fixed ? '\n' : '\t', r]); body += fixed ? '<w:br/>' : '<w:tab/>'; continue; }
        const w = `${pick(WORDS)}${tokens.length}`; // no old word twice, so each kept one can be followed
        tokens.push([w, r], [' ', r]);
        body += `<w:t xml:space="preserve">${spell(w)} </w:t>`;
      }
      inner += `<w:r><w:rPr><w:sz w:val="${r + 2}"/></w:rPr>${body}</w:r>`;
    }
    const old = tokens.map((t) => t[0]).join('');
    // each old word is kept (with its run), replaced or removed; new words are added here and there
    let next = '';
    const kept = []; // [offset in next, word, run]
    for (const [t, r] of tokens) {
      const what = /^\s$/.test(t) ? 0 : rnd(6);
      if (t !== ' ' && rnd(8) === 0) next += `${word()} `; // never glued to a kept word
      if (what === 4) next += word();
      else if (what !== 5) { if (!/^\s$/.test(t)) kept.push([next.length, t, r]); next += t; }
    }
    const before = `<w:p>${T('keep', RED)}</w:p>`;
    const xml = bodyXml(`${before}<w:p>${inner}</w:p>${before}`);
    const out = replaceText(xml, paragraphs(xml)[1], next);
    const label = `round ${round}: ${JSON.stringify([old, next])}`;
    const after = paragraphs(out);
    assert.equal(after[1].text, next, label);
    assert.ok(docx.soundTags(out), label);
    const [head, tail] = xml.split(`<w:p>${inner}</w:p>`);
    assert.ok(out.startsWith(`${head}<w:p>`) && out.endsWith(`</w:p>${tail}`), label);
    // the look of every character: the size of the run it is in now
    const look = [];
    for (const [, sz, body] of out.slice(after[1].start, after[1].end).matchAll(/<w:r><w:rPr><w:sz w:val="(\d+)"\/><\/w:rPr>(.*?)<\/w:r>/g)) {
      for (const s of paragraphs(bodyXml(`<w:p><w:r>${body}</w:r></w:p>`))[0].text) look.push(...Array(s.length).fill(Number(sz) - 2));
    }
    assert.equal(look.length, next.length, label);
    for (const [at, w, r] of kept) assert.deepEqual(look.slice(at, at + w.length), Array(w.length).fill(r), `${label}: ${w}`);
    checked += kept.length;
  }
  assert.ok(checked > 1000, `only ${checked} kept words were checked`);
});

test('tabs stay put while the words on both sides of one trade places', () => {
  same(`<w:r><w:t>red</w:t><w:tab/><w:t>blue</w:t></w:r>`, 'blue\tred', `<w:r><w:t>blue</w:t><w:tab/><w:t>red</w:t></w:r>`);
});

// New text may hold tabs: each is written as <w:tab/> in the run that takes the words, never as a character in a <w:t>.
const TB = '<w:tab/>';
const WT = (t) => `<w:t>${t}</w:t>`;

test('a new tab: inside, at the start, at the end, alone, and two side by side', () => {
  const r = (x) => `<w:r>${x}</w:r>`;
  same(run('ab'), 'a\tb', r(`${WT('a')}${TB}<w:t xml:space="preserve">b</w:t>`));
  same(run('ab'), '\tab', r(`${TB}<w:t xml:space="preserve">ab</w:t>`));
  same(run('ab'), 'ab\t', r(`${WT('ab')}${TB}`));
  same(run('ab'), '\t', r(TB));
  same(run('ab'), '\t\t', r(`${TB}${TB}`));
  same(run('ab'), 'a\t\tb', r(`${WT('a')}${TB}${TB}<w:t xml:space="preserve">b</w:t>`));
  same(run('one two three'), 'one\ttwo\tthree', r(`${WT('one')}${TB}<w:t xml:space="preserve">two</w:t>${TB}<w:t xml:space="preserve">three</w:t>`));
});

test('a new tab: spaces at the edge of every piece are preserved, entities stay as written', () => {
  same(run('a  b'), 'a \t b', `<w:r><w:t xml:space="preserve">a </w:t>${TB}<w:t xml:space="preserve"> b</w:t></w:r>`);
  same(run('x &#8212; &#38; y'), 'x —\t& y', `<w:r><w:t>x &#8212;</w:t>${TB}<w:t xml:space="preserve">&#38; y</w:t></w:r>`);
  same(run('ab'), 'a<\t>&b', `<w:r><w:t>a&lt;</w:t>${TB}<w:t xml:space="preserve">&gt;&amp;b</w:t></w:r>`);
});

test('two blanks on one line: the values and the new tab between them, each old tab and label where it was', () => {
  const line = `${T('Item:', BOLD)}${TAB}${T('Size:', BIG)}${TAB}`;
  // "Size:" starts right where the value goes, so the value joins its run, as words do there
  same(line, 'Item:\tLamp\tSize:\tLarge',
    `${T('Item:', BOLD)}${TAB}<w:r>${BIG}${W('Lamp')}${TB}${W('Size:')}</w:r><w:r>${U}<w:tab/>${W('Large')}</w:r>`);
  // the same with all in one run
  same(`<w:r>${WT('Item:')}${TB}${WT('Size:')}${TB}</w:r>`, 'Item:\tLamp\tSize:\tLarge',
    `<w:r>${WT('Item:')}${TB}${WT('Lamp')}${TB}${W('Size:')}${TB}${W('Large')}</w:r>`);
  // a tab in front of each label: the old ones stay before the same words
  same(`${T('a')}${TAB}${T('end', RED)}`, 'a\tnew\tend', `${T('a')}<w:r>${U}<w:tab/></w:r>${T('new', RED).replace('</w:r>', `${TB}${W('end')}</w:r>`)}`);
});

test('a new tab beside an existing one, and between two looks', () => {
  same(`${TAB}${T('x')}`, '\t\tx', `${TAB}<w:r>${TB}<w:t xml:space="preserve">x</w:t></w:r>`);
  same(TAB, '\t\t', `<w:r>${U}<w:tab/>${TB}</w:r>`);
  same(TAB, 'a\t\t\tb', `<w:r>${U}${W('a')}<w:tab/>${TB}${TB}${W('b')}</w:r>`);
  // on the border of two looks: the run that starts there takes it, as for words
  same(`${T('red', RED)}${T('big', BIG)}`, 'red\tbig', `${T('red', RED)}<w:r>${BIG}${TB}<w:t xml:space="preserve">big</w:t></w:r>`);
  // words kept between old and new tabs keep their runs
  same(`${T('one ', RED)}${TAB}${T('two', BIG)}`, 'one \tx\ty two', `${T('one ', RED)}<w:r>${U}<w:tab/></w:r><w:r>${BIG}${W('x')}${TB}${W('y two')}</w:r>`);
});

test('tabs already there cannot go: fewer of them, or out of order with a line break, is refused', () => {
  const br = '<w:r><w:br/></w:r>';
  const line = `${T('a')}${TAB}${T('b')}${br}${T('c')}`;
  const says = (next, message) => assert.throws(() => edited(line, next), { message }, next);
  const gone = (what) => `edit removes ${what}: all of them must stay, in order: not in v1`;
  says('ab\nc', gone('a tab (the paragraph has 1, the new text 0)'));
  says('a\tbc', gone('a line break (the paragraph has 1, the new text 0)'));
  says('a b\t\tc', gone('a line break (the paragraph has 1, the new text 0)')); // more tabs than before make up for nothing
  says('abc', gone('a tab (the paragraph has 1, the new text 0) and a line break (the paragraph has 1, the new text 0)'));
  // enough of each, out of order: only the kinds the paragraph has are named
  for (const next of ['a\nb\tc', 'a\nb\t\tc']) says(next, "edit moves a tab or line break: all of them must stay, in the paragraph's order: not in v1");
  assert.throws(() => edited(line, 'a\tb\n\nc'), /new text has a line break/);
  assert.equal(paragraphs(edited(line, 'a\t\tb\n\tc'))[0].text, 'a\t\tb\n\tc');
});

test('a paragraph with a non-breaking hyphen takes new tabs and new hyphens', () => {
  const nbh = '<w:r><w:noBreakHyphen/></w:r>';
  same(`${T('co')}${nbh}${T('op')}`, 'a-b\tco-op', `<w:r><w:t xml:space="preserve">a-b</w:t>${TB}<w:t xml:space="preserve">co</w:t></w:r>${nbh}${T('op')}`);
  // a typed hyphen never takes the place the non-breaking one needs
  same(`${T('w x-')}${nbh}`, '-w x-', `${T('-w x')}${nbh}`);
});

test('a tab already there outweighs any number of words: it keeps a place even when the words swap sides', () => {
  same(`<w:r>${WT('q')}${TB}${WT('a b c')}</w:r>`, 'a b c\tq\ty',
    `<w:r>${WT('a b c')}${TB}<w:t xml:space="preserve">q</w:t>${TB}${WT('y')}</w:r>`);
});

test('a new tab next to a field, a form piece or a mark: on the plain side, or refused', () => {
  for (const piece of [FIELD, SIMPLE, DATE]) {
    same(`${T('a ')}${piece}`, 'a\t 7', `<w:r><w:t xml:space="preserve">a</w:t>${TB}<w:t xml:space="preserve"> </w:t></w:r>${piece}`);
    same(`${piece}${T(' end')}`, '7\t end', `${piece}<w:r>${TB}<w:t xml:space="preserve"> end</w:t></w:r>`);
    assert.throws(() => edited(`${T('a ')}${piece}`, 'a 7\t'), /special form/);
    assert.throws(() => edited(piece, '\t7'), /special form/);
    assert.throws(() => edited(`${T('a ')}${piece}`, 'a \t7\t'), /special form/);
  }
  const sym = '<w:r><w:sym w:char="F0FE"/></w:r>';
  assert.throws(() => edited(`${T('cat')}${sym}${T('sat')}`, 'cat\tsat'), /not text/);
  assert.throws(() => edited(`${T('cat')}${sym}${T(' sat')}`, 'cat\t sat'), /not text/); // exactly at the mark
  // a change that ends at the mark is written on that side of it
  same(`${T('cat')}${sym}${T(' sat')}`, 'ca\t sat', `<w:r><w:t xml:space="preserve">ca</w:t>${TB}</w:r>${sym}${T(' sat')}`);
  same(`${TAB}${sym}`, '\t\t', `<w:r>${U}<w:tab/>${TB}</w:r>${sym}`);
  // an existing tab inside a field stays untouched; the new one goes in the plain text
  const inField = `${FC('begin')}${FC('separate')}<w:r><w:tab/></w:r>${FC('end')}`;
  same(`${inField}${T('ab')}`, '\ta\tb', `${inField}<w:r><w:t xml:space="preserve">a</w:t>${TB}<w:t xml:space="preserve">b</w:t></w:r>`);
});

test('a new tab in an empty paragraph, and in an inserted one with the reference paragraph\'s look', () => {
  const look = '<w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs><w:jc w:val="center"/></w:pPr>';
  const made = `<w:r>${TB}<w:t xml:space="preserve">a </w:t>${TB}</w:r>`;
  const empty = ps(`<w:p>${look}</w:p><w:p/>`);
  assert.equal(replaceText(empty.xml, empty.paras[0], '\ta \t'), bodyXml(`<w:p>${look}${made}</w:p><w:p/>`));
  assert.equal(replaceText(empty.xml, empty.paras[1], '\t'), bodyXml(`<w:p>${look}</w:p><w:p><w:r>${TB}</w:r></w:p>`));
  const ref = `<w:p>${look}${run('ref')}</w:p>`;
  const { xml, paras } = ps(ref);
  assert.equal(insertAfter(xml, paras[0], '\ta \t'), bodyXml(`${ref}<w:p>${look}${made}</w:p>`));
  assert.equal(docx.insertBefore(xml, paras[0], '\ta \t'), bodyXml(`<w:p>${look}${made}</w:p>${ref}`));
});

test('tabs through edit(): ledger and history hold the text with its tabs, and verify is ok', () => {
  const { file } = sandbox(miniDocx(`<w:p>${T('Item:')}${TAB}${T('Size:')}${TAB}</w:p>`));
  const doc = bo.open(file, A);
  const [id] = doc.ids.map((x) => x.id);
  const text = 'Item:\tLamp\tSize:\tLarge';
  bo.edit(doc, { op: 'replace', chunk: id, text }, A);
  bo.edit(doc, { op: 'insertAfter', chunk: id, text: 'Qty:\t2' }, A);
  bo.edit(doc, { op: 'insertBefore', chunk: id, text: '\tForm' }, A);
  assert.deepEqual(paragraphs(docXml(file)).map((p) => p.text), ['\tForm', text, 'Qty:\t2']);
  assert.doesNotMatch(docXml(file), /\t/);
  assert.deepEqual(bo.history(file).slice(1).map((e) => e.changes[0].after_text), [text, 'Qty:\t2', '\tForm']);
  assert.ok(Object.values(logLines(file)[1].text).includes(text));
  assert.equal(bo.find(doc, 'Lamp\tSize')[0].chunk, id);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('hundreds of tabs: new ones are paired and written, and a very long paragraph still is', () => {
  for (const n of [500, 4000]) { // 4000: too big for one lcs table, the earliest pairing is taken
    const xml = bodyXml(`<w:p><w:r>${`${WT('word ')}${TB}`.repeat(n)}</w:r></w:p>`);
    const next = `${'word \tnew\t'.repeat(n)}`;
    const start = process.cpuUsage();
    const out = replaceText(xml, paragraphs(xml)[0], next);
    const used = process.cpuUsage(start);
    assert.equal(paragraphs(out)[0].text, next);
    assert.ok(docx.soundTags(out));
    assert.ok((used.user + used.system) / 1000 < 10000, `${n} tabs took ${(used.user + used.system) / 1000} ms CPU`);
  }
});

// ---------------------------------------------------------------- one tag reader (PRD step 8)
/** A reader that is not ours: one character at a time, no regex. Comments, CDATA and instructions are skipped. */
function readXml(xml) {
  const root = { name: '', attrs: {}, kids: [] };
  const open = [root];
  let text = '';
  let i = 0;
  const space = (c) => c === ' ' || c === '\n' || c === '\r' || c === '\t';
  const skip = () => { while (space(xml[i])) i += 1; };
  const past = (end) => { const at = xml.indexOf(end, i); assert.ok(at >= 0, `no ${end}`); i = at + end.length; };
  const word = () => { let w = ''; while (i < xml.length && !space(xml[i]) && xml[i] !== '/' && xml[i] !== '>' && xml[i] !== '=') w += xml[i++]; return w; };
  const flush = () => {
    const parts = text.split('&');
    const names = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
    let out = parts[0];
    for (const part of parts.slice(1)) { const n = part.indexOf(';'); out += names[part.slice(0, n)] + part.slice(n + 1); }
    if (out) open.at(-1).kids.push(out);
    text = '';
  };
  while (i < xml.length) {
    if (xml[i] !== '<') { text += xml[i++]; continue; }
    flush();
    if (xml.startsWith('<!--', i)) past('-->');
    else if (xml.startsWith('<![CDATA[', i)) past(']]>');
    else if (xml.startsWith('<?', i)) past('?>');
    else if (xml.startsWith('</', i)) { i += 2; const name = word(); skip(); assert.equal(xml[i++], '>'); assert.equal(open.pop().name, name); } else {
      i += 1;
      const el = { name: word(), attrs: {}, kids: [] };
      open.at(-1).kids.push(el);
      for (skip(); xml[i] !== '>' && xml[i] !== '/'; skip()) {
        const key = word();
        skip(); assert.equal(xml[i++], '='); skip();
        const quote = xml[i++];
        assert.ok(quote === '"' || quote === "'", `${el.name} ${key}: no quote`);
        assert.ok(!(key in el.attrs), `${key} twice on ${el.name}`);
        const from = i;
        past(quote);
        el.attrs[key] = xml.slice(from, i - 1);
      }
      if (xml[i] === '/') { i += 1; assert.equal(xml[i++], '>'); } else { i += 1; open.push(el); }
    }
  }
  assert.equal(open.length, 1, 'unclosed tags');
  return root;
}
/** Every element of `node`, itself first, in document order. */
function* elements(node) {
  yield node;
  for (const k of node.kids) if (typeof k !== 'string') yield* elements(k);
}
/** The text of every paragraph, as the other reader sees it. */
function otherTexts(xml) {
  const own = (node) => node.kids.map((k) => {
    if (typeof k === 'string') return node.name === 'w:t' ? k : '';
    if (['w:p', 'w:pPr', 'w:del', 'w:moveFrom'].includes(k.name)) return '';
    return { 'w:tab': '\t', 'w:br': '\n', 'w:cr': '\n', 'w:noBreakHyphen': '-' }[k.name] ?? own(k);
  }).join('');
  return [...elements(readXml(xml))].filter((e) => e.name === 'w:p').map(own);
}

const OUR = 'w:author="a (bareoffice)" w:date="2026-01-01T00:00:00Z"';
const par = (inner) => `<w:p>${inner}</w:p>`;
const BOXED = (a, b) => `<w:txbxContent>${par(T(a))}${b ? par(T(b)) : ''}</w:txbxContent>`;
const WR = (t) => `<w:r><w:t>${t}</w:t></w:r>`;
const IN_RUN = (x) => `<w:r>${x}</w:r>`;
// every tag the reader looks for, at least once; each paragraph has words of its own
const EVERY = [
  par('<w:r><w:rPr><w:b/></w:rPr><w:t>one two three</w:t></w:r>'), // 0
  par(`<w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs><w:jc w:val="center"/></w:pPr>${WR('Name:')}${IN_RUN('<w:tab/>')}`), // 1
  par(`${IN_RUN('<w:br/>')}${WR('after break')}`), // 2
  par(`${WR('cr')}${IN_RUN('<w:cr/>')}${IN_RUN('<w:noBreakHyphen/>')}`), // 3
  par('<w:pPr><w:jc w:val="right"/></w:pPr>'), // 4
  `<w:tbl><w:tr><w:tc>${par(WR('cell one'))}${par(WR('cell two'))}</w:tc></w:tr></w:tbl>`, // 5, 6
  par(`${WR('host')}${IN_RUN(`<w:pict>${BOXED('box one', 'box two')}</w:pict>`)}`), // 7, 8, 9
  par(IN_RUN(`<mc:AlternateContent><mc:Choice Requires="wps">${BOXED('twin')}</mc:Choice><mc:Fallback>${BOXED('twin')}</mc:Fallback></mc:AlternateContent>`)), // 10, 11, 12
  par(`<w:ins w:id="1" ${OUR}>${WR('added')}</w:ins>${T(' kept')}`), // 13
  par(`<w:del w:id="2" ${OUR}><w:r><w:delText>struck</w:delText><w:tab/></w:r></w:del>${WR('left')}`), // 14
  par(`<w:pPr><w:jc w:val="left"/></w:pPr>${WR('the end')}`), // 15
].join('') + '<w:sectPr><w:pgSz w:w="1"/></w:sectPr>';
const TRACK = [{ name: 'word/settings.xml', data: Buffer.from('<w:settings xmlns:w="u"><w:trackRevisions/></w:settings>') }];
const START = otherTexts(bodyXml(EVERY));

const set = (i, text) => (t) => t.with(i, text);
const rp = (i, text, no) => ({ op: 'replace', i, text, no, want: set(i, text) });
const ib = (i) => ({ op: 'insertBefore', i, text: 'new', want: (t) => t.toSpliced(i, 0, 'new') });
const ia = (i) => ({ op: 'insertAfter', i, text: 'new', want: (t) => t.toSpliced(i + 1, 0, 'new') });
const rm = (i) => ({ op: 'delete', i, want: (t) => t.toSpliced(i, 1) });
const mv = (side, i, anchor, want) => ({ op: `move${side}`, i, anchor, want });
const REPLACES = [rp(0, 'one 2 three'), rp(1, 'Name:\tJo'), rp(2, 'Hi\nafter break'), rp(3, 'cr\nY-'), rp(3, 'cr\n-Z'), rp(4, 'filled'), rp(5, 'cell 1')];
const OFF = [...REPLACES, rp(8, 'box 1'), rp(11, 'x', true), rp(13, 'x', true), rp(15, 'the last'),
  ib(0), ia(0), ib(5), ia(9), ia(15), rm(0), rm(6), rm(8),
  mv('After', 0, 2, (t) => [t[1], t[2], t[0], ...t.slice(3)]), mv('Before', 15, 1, (t) => [t[0], t[15], ...t.slice(1, 15)])];
const ON = [...REPLACES, ib(0), ia(0), ia(15), ...[0, 1, 2, 3, 5].map((i) => ({ op: 'delete', i, want: set(i, '') }))];

/**
 * One edit through the public API, on a store of its own: {xml} or {refused}. A refusal changes nothing; what was written
 * is checked with the other reader, against the ledger too.
 */
function editOne(body, e, tracked) {
  const { dir, file } = sandbox(miniDocx(body, {}, tracked ? TRACK : []));
  try {
    const before = otherTexts(docXml(file));
    const doc = bo.open(file, A);
    assert.deepEqual(doc.ids.map((x) => x.h), before.map((t) => sha(t)), 'open: the log has other words than the file');
    const had = snap(file);
    const op = { op: e.op, chunk: doc.ids[e.i].id, ...(e.text === undefined ? {} : { text: e.text }), ...(e.anchor === undefined ? {} : { anchor: doc.ids[e.anchor].id }) };
    try { bo.edit(doc, op, A); } catch (err) {
      assert.deepEqual(snap(file), had, 'a refusal changed something');
      return { refused: err.message };
    }
    const xml = docXml(file);
    const after = otherTexts(xml);
    for (const c of logLines(file).at(-1).changes) {
      const i = Number(c.addr.slice(2)) - 1;
      if (c.before) assert.equal(c.before, `sha256:${sha(before[i])}`, 'the log names words that were not there');
      if (c.after) assert.equal(c.after, `sha256:${sha(after[i])}`, 'the log names words that are not there');
    }
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
    return { xml: xml.replace(/ w:date="[^"]*"/g, ' w:date=""'), texts: after }; // the time of a mark is not compared
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
}

/** What the plain document gives, worked out once: and that it is what was asked. */
let plain;
const plainly = () => (plain ??= [[OFF, false], [ON, true]].map(([list, tracked]) => list.map((e) => {
  const got = editOne(EVERY, e, tracked);
  const what = `plain ${e.op} ${e.i} tracked=${tracked}: ${got.refused}`;
  assert.equal(!!got.refused, !!e.no, what);
  if (!e.no) assert.deepEqual(got.texts, e.want(START), what);
  return got;
})));

const shape = (body) => paragraphs(bodyXml(body)).map((p) => [p.text, p.leaf, p.mustStay, p.twin]);
/** `odd` is EVERY written another way; `strip` takes that way out again. Read the same, every edit gives the same. */
function sameAs(odd, strip, label, edits = true) {
  assert.deepEqual(otherTexts(bodyXml(odd)), START, `${label}: the test's own document`);
  assert.deepEqual(shape(odd), shape(EVERY), `${label}: read`);
  if (!edits) return;
  const want = plainly();
  [[OFF, false], [ON, true]].forEach(([list, tracked], k) => list.forEach((e, n) => {
    const what = `${label}: ${e.op} ${e.i} ${e.text ?? ''} tracked=${tracked}`;
    let got;
    try { got = editOne(odd, e, tracked); } catch (err) { err.message = `${what}: ${err.message}`; throw err; }
    if (want[k][n].refused) assert.equal(got.refused, want[k][n].refused, what);
    else {
      assert.equal(got.refused, undefined, what);
      assert.equal(strip(got.xml), want[k][n].xml, what);
    }
  }));
}

test('the plain document of the step 8 tests: every edit does what was asked', () => { plainly(); });

// Valid XML: a `>` may stand in a quoted value (a `<` may not).
const VALUES = [...['a>b', 'a/>', 'a/>b', '>', '/>'].flatMap((v) => [`"${v}"`, `'${v}'`]), `"it's > that"`, `'say "x/>" >'`];
// every value is read; these are edited too (an edit each, for every op, is some seconds a value)
const EDITED = ['"a>b"', "'/>'", '"a/>b"', `"it's > that"`];
const TAGS = ['w:p', 'w:pPr', 'w:t', 'w:r', 'w:tab', 'w:br', 'w:cr', 'w:noBreakHyphen', 'w:tc', 'w:tbl', 'w:txbxContent', 'mc:AlternateContent', 'mc:Choice', 'w:ins', 'w:del'];
for (const tag of TAGS) {
  test(`a > inside a quoted value on <${tag}>: read and edited as without the attribute`, () => {
    for (const v of VALUES) {
      const attr = ` w:x=${v}`;
      const odd = EVERY.replace(new RegExp(`<${tag}(?=[ />])`, 'g'), (m) => m + attr);
      assert.notEqual(odd, EVERY);
      sameAs(odd, (xml) => xml.replaceAll(attr, ''), `<${tag}${attr}>`, EDITED.includes(v));
    }
  });
}

const GHOST = '<!-- </w:p></w:tc><w:p><w:r><w:t>ghost</w:t></w:r> -->';
const SPELLINGS = {
  'a space before the > of every closing tag': [EVERY.replace(/<\/([\w:]+)>/g, '</$1 >'), (x) => x.replace(/<\/([\w:]+) >/g, '</$1>')],
  '<w:pPr > with a space, tab stops in it': [EVERY.replaceAll('<w:pPr>', '<w:pPr >'), (x) => x.replaceAll('<w:pPr >', '<w:pPr>')],
  'comments holding paragraphs and words, between and inside paragraphs': [EVERY.replace(/<w:p>|<w:r>|<\/w:p>/g, (m) => GHOST + m), (x) => x.replaceAll(GHOST, '')],
};
for (const [name, [odd, strip]] of Object.entries(SPELLINGS)) {
  test(`${name}: read and edited as without it`, () => sameAs(odd, strip, name));
}

// ---------------------------------------------------------------- an inserted paragraph carries its neighbour's namespaces
/** Every prefix used in `xml` is declared where it is used. */
function assertDeclared(xml) {
  const walk = (el, known) => {
    const here = new Set([...known, ...Object.keys(el.attrs).filter((k) => k.startsWith('xmlns:')).map((k) => k.slice(6))]);
    const used = [el.name, ...Object.keys(el.attrs).filter((k) => !k.startsWith('xmlns'))].filter((n) => n.includes(':')).map((n) => n.split(':')[0]);
    const skipped = Object.entries(el.attrs).filter(([k]) => k === 'mc:Ignorable').flatMap(([, v]) => v.split(' '));
    for (const prefix of [...used, ...skipped]) assert.ok(here.has(prefix), `<${el.name}>: prefix ${prefix} is not declared`);
    for (const k of el.kids) if (typeof k !== 'string') walk(k, here);
  };
  for (const k of readXml(xml).kids) if (typeof k !== 'string') walk(k, ['xml']);
}
const CARRIED = { 'xmlns:w14': 'u14', 'xmlns:mc': 'umc', 'mc:Ignorable': 'w14' };
const PREFIXED = {
  'double quotes': '<w:p xmlns:w14="u14" w14:paraId="1" xmlns:mc="umc" w:rsidR="2" mc:Ignorable="w14">',
  'single quotes and line breaks': "<w:p\n xmlns:mc='umc'\n mc:Ignorable='w14' w14:paraId='1'\n xmlns:w14='u14' w:rsidR='2'>",
};
for (const [name, head] of Object.entries(PREFIXED)) {
  test(`insert next to a paragraph that declares its own prefix (${name}): the new one declares it too`, () => {
    const ref = `${head}<w:pPr><w14:x w14:val="1"/></w:pPr>${WR('ref')}</w:p>`;
    for (const [op, rest, tracked] of [['insertBefore', par(WR('tail')), false], ['insertAfter', par(WR('tail')), false],
      ['insertBefore', par(WR('tail')), true], ['insertAfter', par(WR('tail')), true], ['insertAfter', '<w:sectPr/>', true]]) {
      const got = editOne(ref + rest, { op, i: 0, text: 'new' }, tracked);
      const what = `${op} tracked=${tracked} before ${rest}`;
      assert.equal(got.refused, undefined, what);
      const paras = [...elements(readXml(got.xml))].filter((e) => e.name === 'w:p');
      const added = paras[op === 'insertBefore' ? 0 : 1];
      assert.deepEqual(added.attrs, CARRIED, what); // no w14:paraId, no w:rsidR; twice would not have parsed
      assertDeclared(got.xml);
    }
  });
}

test('insert next to a paragraph with no declarations and no mc: attributes gives a bare <w:p>', () => {
  for (const tracked of [false, true]) {
    const got = editOne(`<w:p w:rsidR="2" w:rsidRDefault="3">${WR('ref')}</w:p>${par(WR('tail'))}`, { op: 'insertAfter', i: 0, text: 'new' }, tracked);
    assert.match(got.xml, /ref<\/w:t><\/w:r><\/w:p><w:p>(<w:pPr>|<w:r>|<w:ins )/);
  }
});
