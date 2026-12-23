// The XML layer: numeric entities survive an edit nearby, and the table-cell delete guard reads structure, not a window of text.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import * as docx from '../src/docx.js';
import * as bo from '../src/index.js';
import { A, bodyXml, docXml, miniDocx, refused, sandbox } from './helpers.js';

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
  assert.throws(() => replaceText(xml, paras[0], 'a\rb'), /tab or line break/);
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
  ['> and < inside quoted attribute values', `<a x="1>2" y='</a>' z="'"><b q='"/>'></b></a>`],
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
const T = (t, rPr = '') => `<w:r>${rPr}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const FC = (type) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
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
