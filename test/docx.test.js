// The XML layer: numeric entities survive an edit nearby, and the table-cell delete guard reads structure, not a window of text.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { paragraphs, replaceText, deleteParagraph } from '../src/docx.js';
import { bodyXml } from './helpers.js';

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
