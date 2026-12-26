// Track Changes (D44): agent edits as Word tracked changes, and what a person's Accept or Reject leaves behind.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import * as bo from '../src/index.js';
import { paragraphs, replaceText, soundTags } from '../src/docx.js';
import { entryData, readZip, replaceEntry } from '../src/zip.js';
import { sandbox, miniDocx, bodyXml, docXml, texts, logLines, refused, sha, FC, T, A } from './helpers.js';

const P = (inner) => `<w:p>${inner}</w:p>`;
const BY_WHO = 'w:author="a" w:date="2026-01-01T00:00:00Z"';

// ---------------------------------------------------------------- the reader: nothing inside <w:del>
test('nothing inside <w:del> is read: not its tabs, line breaks or non-breaking hyphens either', () => {
  const gone = `<w:del w:id="1" ${BY_WHO}><w:r><w:delText>Name:</w:delText><w:tab/><w:br/><w:cr/><w:noBreakHyphen/><w:t>stray</w:t></w:r></w:del>`;
  const xml = bodyXml(`${P(gone)}${P(`${T('a')}${gone}${T('b')}`)}${P(`<w:pPr><w:rPr><w:del w:id="2" ${BY_WHO}/></w:rPr></w:pPr><w:r><w:tab/></w:r>`)}`);
  assert.deepEqual(paragraphs(xml).map((p) => p.text), ['', 'ab', '\t']);
});

// ---------------------------------------------------------------- helpers: a document, a person in Word, and a strict reading
const SETTINGS = (val) => [{ name: 'word/settings.xml', data: Buffer.from(`<w:settings xmlns:w="u"><w:zoom w:percent="100"/>${val}</w:settings>`) }];
const ON = SETTINGS('<w:trackRevisions/>');
const SECT = '<w:sectPr><w:pgSz w:w="1"/></w:sectPr>';
const R = (t, rPr = '') => T(t, rPr ? `<w:rPr>${rPr}</w:rPr>` : '');
const doc = (body, settings = ON) => miniDocx(body, {}, settings);
const start = (body, settings, actor = A) => {
  const box = sandbox(doc(body, settings));
  return { ...box, d: bo.open(box.file, actor) };
};
const lines = (...t) => t.map((x) => P(R(x))).join('') + SECT;
const id = (d, n) => d.ids[n].id;
const rep = (chunk, text) => ({ op: 'replace', chunk, text });
const after = (chunk, text) => ({ op: 'insertAfter', chunk, text });
const before = (chunk, text) => ({ op: 'insertBefore', chunk, text });
const del = (chunk) => ({ op: 'delete', chunk });

/**
 * Accept All or Reject All as ECMA-376 has it: our reading of it, not Word. The dropped kind goes with all it holds, the
 * other loses its wrapper, and a paragraph whose mark is of the dropped kind hands what is left of it to the next one.
 */
function settle(xml, how) {
  const drop = how === 'accept' ? 'del' : 'ins';
  const keep = how === 'accept' ? 'ins' : 'del';
  let carry = '';
  const out = xml.replace(/<w:p(?:\s[^>]*)?\/>|<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g, (p) => {
    const gone = new RegExp(`<w:${drop} [^>]*/>`).test(p);
    const open = /^<w:p(?:\s[^>]*?)?(?=\/?>)/.exec(p)[0];
    const body = p.slice(p.indexOf('>') + 1, p.endsWith('/>') ? p.indexOf('>') + 1 : -'</w:p>'.length)
      .replace(new RegExp(`<w:${drop} [^>]*[^/]>[\\s\\S]*?</w:${drop}>`, 'g'), '')
      .replace(new RegExp(`<w:${keep} [^>]*[^/]>([\\s\\S]*?)</w:${keep}>`, 'g'), '$1')
      .replace(/<w:(?:ins|del) [^>]*\/>/g, '').replaceAll('w:delText', 'w:t');
    const pPr = /^<w:pPr>[\s\S]*?<\/w:pPr>/.exec(body)?.[0] ?? '';
    const content = carry + body.slice(pPr.length);
    carry = '';
    if (gone) { carry = content; return ''; }
    return `${open}>${pPr}${content}</w:p>`;
  });
  assert.equal(carry, '', 'a removed paragraph mark with no paragraph after it');
  return out;
}

/**
 * What a person sees: for each paragraph its properties and, in order, each character with the look of its run and what it
 * stands in, and everything that is not a character where it is. How the text is cut into runs does not show, nor does a
 * run or hyperlink with nothing in it (a plain replace can leave one; after Accept All the same place has none).
 */
function looks(xml) {
  const flat = xml.replaceAll('<w:rPr></w:rPr>', '').replaceAll('<w:pPr></w:pPr>', '').replace(/<w:t(?: [^>]*)?><\/w:t>/g, '')
    .replace(/<w:r(?: [^>]*)?>(?:<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?<\/w:r>/g, '').replace(/<w:hyperlink [^>]*><\/w:hyperlink>/g, '');
  return (flat.match(/<w:p(?:\s[^>]*)?\/>|<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) ?? []).map((p) => {
    const pPr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(p)?.[0] ?? '';
    const items = [];
    const inside = [];
    let look = '';
    const body = p.slice(p.indexOf('>') + 1, p.endsWith('/>') ? p.indexOf('>') + 1 : -'</w:p>'.length).replace(pPr, '');
    for (const [tok, rPr] of body.matchAll(/(<w:rPr>[\s\S]*?<\/w:rPr>)|<[^>]*>|[^<]+/g)) {
      if (rPr) look = rPr;
      else if (/^<w:r[\s>]/.test(tok) || tok === '</w:r>') look = '';
      else if (/^<\/?w:(?:r|t)[\s>/]/.test(tok)) continue;
      else if (/^<w:(?:hyperlink|smartTag|sdt|sdtContent)[\s>]/.test(tok)) { inside.push(tok); items.push(tok); } else if (/^<\/w:(?:hyperlink|smartTag|sdt|sdtContent)>/.test(tok)) { inside.pop(); items.push(tok); } else if (tok.startsWith('<')) items.push(`${tok}${look}`);
      else for (const ch of tok.replaceAll('&lt;', '<').replaceAll('&gt;', '>').replaceAll('&quot;', '"').replaceAll('&amp;', '&')) items.push(`${ch}|${look}|${inside.join('')}`);
    }
    return { pPr, items };
  });
}

/** What a person does in Word: the file is saved with every mark accepted or rejected. */
function person(file, how) {
  const zip = readZip(fs.readFileSync(file));
  fs.writeFileSync(file, replaceEntry(zip, 'word/document.xml', Buffer.from(settle(docXml(file), how))));
}
/** Open again after a person: at most one `outside` line, which tells the truth, and a log that verifies. */
function reopen(file, d, expectIds) {
  const had = logLines(file).length;
  const again = bo.open(file, A);
  const added = logLines(file).slice(had);
  assert.deepEqual(added.map((l) => [l.op, l.actor]), [['outside', 'unknown'], ['open', A.actor]]);
  for (const c of added[0].changes) {
    const was = c.before && d.ids.find((x) => x.id === c.chunk);
    if (c.before) assert.equal(`sha256:${was.h}`, c.before, 'the outside line names words that chunk did not hold');
    if (c.after) assert.ok(texts(file).some((t) => `sha256:${sha(t)}` === c.after));
  }
  assert.deepEqual(again.ids.map((x) => x.h), texts(file).map((t) => sha(t)));
  if (expectIds) assert.deepEqual(again.ids.map((x) => x.id), expectIds);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  return { again, changes: added[0].changes };
}

// ---------------------------------------------------------------- the switch
test('the switch: on when w:trackRevisions is there, unless w:val says no; no settings part means off', () => {
  for (const [settings, on] of [[ON, true], [SETTINGS('<w:trackRevisions w:val="true"/>'), true], [SETTINGS('<w:trackRevisions w:val="1"/>'), true], [SETTINGS("<w:trackRevisions w:val='on' />"), true],
    [SETTINGS('<w:trackRevisions w:val="false"/>'), false], [SETTINGS('<w:trackRevisions w:val="0"/>'), false], [SETTINGS("<w:trackRevisions w:val='off'/>"), false],
    [SETTINGS(''), false], [SETTINGS('<!-- <w:trackRevisions/> -->'), false], [[], false]]) {
    const { d, file } = start(lines('one', 'two', 'three'), settings);
    assert.equal(d.trackChanges, on, settings[0]?.data.toString());
    bo.edit(d, [rep(id(d, 0), 'uno'), after(id(d, 1), 'mid'), del(id(d, 1))], A);
    assert.equal(/<w:(ins|del) /.test(docXml(file)), on);
    assert.deepEqual(texts(file), on ? ['uno', '', 'mid', 'three'] : ['uno', 'mid', 'three']);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  }
});

test('the switch off: the bytes are those of an edit without the switch, with nothing new in the file', () => {
  const body = P(R('We open at nine.', '<w:b/>')) + P(R('two')) + P(R('three')) + SECT;
  const { d, file } = start(body, SETTINGS('<w:trackRevisions w:val="false"/>'));
  bo.edit(d, [rep(id(d, 0), 'We open at ten.'), after(id(d, 1), 'new'), del(id(d, 2)), { op: 'moveBefore', chunk: id(d, 1), anchor: id(d, 0) }], A);
  assert.equal(docXml(file), bodyXml(`${P(R('two'))}<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">We open at ten.</w:t></w:r></w:p>${P('<w:r><w:t xml:space="preserve">new</w:t></w:r>')}${SECT}`));
});

test('a settings part that cannot be read: the document is read as before, and no edit is made', () => {
  const { d, file } = start(lines('one'), SETTINGS('<w:x <'));
  assert.equal(bo.find(d, 'one').length, 1);
  refused(file, () => bo.edit(d, rep(id(d, 0), 'uno'), A), /word\/settings\.xml cannot be read/);
});

// ---------------------------------------------------------------- the marks, and what a person gets back
const AT = /w:date="\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ"/;

test('replace: only the changed words are marked, whole words, each struck run with its look', () => {
  const body = P(R('We open on Tuesday at ', '<w:i/>') + R('nine', '<w:b/>') + R(' sharp.')) + SECT;
  const { d, file } = start(body);
  bo.edit(d, rep(id(d, 0), 'We open on Thursday at half past ten sharp.'), A);
  const xml = docXml(file);
  assert.deepEqual([...xml.matchAll(/<w:delText[^>]*>([^<]*)</g)].map((m) => m[1]), ['Tuesday', 'nine']);
  assert.deepEqual([...xml.matchAll(/<w:ins [^>]*><w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:t[^>]*>([^<]*)</g)].map((m) => m[1]), ['Thursday', 'half past ten']);
  assert.match(xml, AT);
  assert.equal(new Set([...xml.matchAll(/ w:id="(\d+)"/g)].map((m) => m[1])).size, 4);
  assert.deepEqual(looks(settle(xml, 'reject')), looks(bodyXml(body)));
});

test('the author is the actor with " (bareoffice)", escaped, and still known as ours when the file is opened again', () => {
  const actor = { actor: 'a&b <c> "d" \'e\'' };
  const { d, file } = start(lines('one', 'two'), ON, actor);
  bo.edit(d, rep(id(d, 0), 'uno'), actor);
  assert.match(docXml(file), /w:author="a&amp;b &lt;c&gt; &quot;d&quot; 'e' \(bareoffice\)"/);
  assert.deepEqual(texts(file), ['uno', 'two']);
  const again = bo.open(file, actor);
  bo.edit(again, after(id(again, 1), 'three'), actor);
  assert.deepEqual(texts(file), ['uno', 'two', 'three']);
});

test('an actor name XML cannot hold is refused when it would be written into the file', () => {
  const bad = { actor: 'a￾' };
  const { d, file } = start(lines('one', 'two'), ON, bad);
  refused(file, () => bo.edit(d, rep(id(d, 0), 'uno'), bad), /actor name has a character XML cannot hold/);
});

test('a w:id of ours is never used twice, over lists, calls and opens', () => {
  const { d, file } = start(lines('one', 'two', 'three', 'four', 'five'));
  bo.edit(d, [rep(id(d, 0), 'uno'), del(id(d, 1))], A);
  const again = bo.open(file, A);
  bo.edit(again, rep(id(again, 2), 'tres'), A);
  bo.edit(again, after(id(again, 4), 'six'), A);
  const ids = [...docXml(file).matchAll(/<w:(?:ins|del) w:id="(\d+)"/g)].map((m) => m[1]);
  assert.equal(new Set(ids).size, ids.length);
  assert.equal(ids.length, 8);
});

test('two changes that whole words would bring on top of each other are marked as one', () => {
  // the first change is moved off the place beside the field, and then touches the second inside one word
  const xml = bodyXml(P(`<w:r><w:t>a.babb</w:t></w:r><w:fldSimple><w:r><w:t>aa .</w:t></w:r></w:fldSimple><w:r><w:tab/></w:r>`));
  const next = 'a.aaa abbaa .a\t';
  const marked = replaceText(xml, paragraphs(xml)[0], next, BY);
  assert.equal(paragraphs(marked)[0].text, next);
  assert.deepEqual(looks(settle(marked, 'accept')), looks(replaceText(xml, paragraphs(xml)[0], next)));
  assert.deepEqual(looks(settle(marked, 'reject')), looks(xml));
});

test('a piece cut from a w:t keeps its spaces', () => {
  const xml = bodyXml(P('<w:r><w:t>one two three</w:t></w:r>'));
  const marked = replaceText(xml, paragraphs(xml)[0], 'one 2 three', BY);
  assert.match(marked, /<w:t xml:space="preserve">one <\/w:t>/);
  assert.match(marked, /<w:t xml:space="preserve"> three<\/w:t>/);
});

/** Each op on a document of mixed look: accept gives what the plain edit writes, reject gives the old document. */
const MIXED = '<w:pPr><w:jc w:val="center"/><w:rPr><w:i/></w:rPr></w:pPr>';
const BODY = P(R('Heading line', '<w:b/>'))
  + P(`${MIXED}${R('Please do ', '')}${R('not ever park', '<w:b/>')}${R(' in the yard.', '<w:color w:val="FF0000"/>')}`)
  + P('<w:r><w:t>Name:</w:t><w:tab/><w:br/><w:noBreakHyphen/><w:t>x</w:t></w:r>')
  + P(`<w:hyperlink r:id="rId1">${R('our site', '<w:u/>')}</w:hyperlink>${R(' is here')}`)
  + P(R('last but one'))
  + P(`${MIXED}${R('The last line.', '<w:b/>')}`)
  + SECT;
const OPS = {
  replace: [(d) => rep(id(d, 1), 'Please do not park in the back yard.')],
  'replace beside a tab, a break and a hyphen': [(d) => rep(id(d, 2), 'Name:\tSam\n new-x')],
  'replace across a hyperlink edge': [(d) => rep(id(d, 3), 'our new site is there')],
  insertAfter: [(d) => after(id(d, 1), 'A new\tline.')],
  insertBefore: [(d) => before(id(d, 0), 'First.')],
  'insert after the last paragraph': [(d) => after(id(d, 5), 'The very last.')],
  'insert before the last paragraph': [(d) => before(id(d, 5), 'Nearly last.')],
  delete: [(d) => del(id(d, 1))],
  'delete with tab, break and hyphen': [(d) => del(id(d, 2))],
  'delete with a hyperlink': [(d) => del(id(d, 3))],
  'delete beside an insert': [(d) => after(id(d, 0), 'In.'), (d) => del(id(d, 1))],
};
const insideXml = (bytes) => entryData(readZip(bytes).entries.find((e) => e.name === 'word/document.xml')).toString('utf8');
for (const [name, ops] of Object.entries(OPS)) {
  test(`${name}: accept all is the plain edit, reject all is the old document, and the log follows both`, () => {
    const list = (d) => ops.map((f) => f(d));
    const plain = start(BODY, []);
    bo.edit(plain.d, list(plain.d), A);
    const wanted = looks(docXml(plain.file));
    for (const how of ['accept', 'reject']) {
      const { d, file } = start(BODY);
      const old = fs.readFileSync(file);
      const had = d.ids.map((x) => x.id);
      const made = list(d);
      bo.edit(d, made, A);
      assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
      const marked = d.ids.map((x) => x.id);
      person(file, how);
      assert.deepEqual(looks(docXml(file)), how === 'accept' ? wanted : looks(insideXml(old)), how);
      const deleted = made.filter((o) => o.op === 'delete').map((o) => o.chunk);
      const added = marked.filter((x) => !had.includes(x));
      const gone = how === 'accept' ? deleted : added;
      // rejected side by side, the restored paragraph and the added one are told apart by place only: the restored one
      // takes the added one's ID. Only untouched paragraphs keep theirs for certain.
      if (name === 'delete beside an insert' && how === 'reject') {
        const { again } = reopen(file, d);
        const untouched = had.filter((x) => !deleted.includes(x));
        assert.deepEqual(again.ids.map((x) => x.id).filter((x) => untouched.includes(x)), untouched);
        assert.equal(again.ids[1].id, added[0]);
      } else reopen(file, d, marked.filter((x) => !gone.includes(x)));
    }
  });
}

test('a deleted paragraph stays, reads as empty, and its line says these words, now none', () => {
  const { d, file } = start(lines('keep', 'Gone soon.', 'keep too'));
  const chunk = id(d, 1);
  bo.edit(d, del(chunk), A);
  assert.deepEqual(d.ids.map((x) => x.id)[1], chunk);
  assert.deepEqual(texts(file), ['keep', '', 'keep too']);
  assert.match(docXml(file), /<w:pPr><w:rPr><w:del [^>]*\/><\/w:rPr><\/w:pPr><w:del [^>]*><w:r><w:delText xml:space="preserve">Gone soon\.<\/w:delText><\/w:r><\/w:del>/);
  const [event] = bo.history(file, chunk).slice(-1);
  assert.equal(event.op, 'delete');
  assert.deepEqual(event.changes, [{ chunk, addr: 'p:2', before: `sha256:${sha('Gone soon.')}`, after: `sha256:${sha('')}`, before_text: 'Gone soon.', after_text: '' }]);
});

test('a replace and an insert, accepted: the outside line lists no change; rejected: it shows the old words back', () => {
  for (const [how, n] of [['accept', 0], ['reject', 1]]) {
    const { d, file } = start(lines('one', 'two', 'three'));
    bo.edit(d, rep(id(d, 0), 'uno'), A);
    person(file, how);
    const { changes } = reopen(file, d, d.ids.map((x) => x.id));
    assert.equal(changes.length, n);
    if (n) assert.equal(changes[0].after, `sha256:${sha('one')}`);
  }
});

test('the paragraph mark goes into the w:pPr in schema order: first in its w:rPr, which comes last', () => {
  const pPr = '<w:pPr><w:pStyle w:val="Q"/><w:rPr><w:b/></w:rPr></w:pPr>';
  const { d, file } = start(P(`${pPr}${R('a')}`) + P(`<w:pPr><w:jc w:val="left"/></w:pPr>${R('b')}`) + P('<w:pPr/>') + P(R('c')) + SECT);
  bo.edit(d, [del(id(d, 0)), del(id(d, 1)), del(id(d, 2))], A);
  const xml = docXml(file);
  assert.match(xml, /<w:pStyle w:val="Q"\/><w:rPr><w:del [^>]*\/><w:b\/><\/w:rPr><\/w:pPr>/);
  assert.match(xml, /<w:jc w:val="left"\/><w:rPr><w:del [^>]*\/><\/w:rPr><\/w:pPr>/);
  assert.match(xml, /<w:p><w:pPr><w:rPr><w:del [^>]*\/><\/w:rPr><\/w:pPr><\/w:p>/);
});

test('an empty and a self-closed paragraph: insert, replace and delete', () => {
  const { d, file } = start(`<w:p/>${P('')}${P(R('z'))}${SECT}`);
  bo.edit(d, [del(id(d, 0)), rep(id(d, 1), 'now words')], A);
  assert.match(docXml(file), /<w:p><w:pPr><w:rPr><w:del [^>]*\/><\/w:rPr><\/w:pPr><\/w:p>/);
  assert.match(docXml(file), /<w:p><w:ins [^>]*><w:r><w:t xml:space="preserve">now words<\/w:t><\/w:r><\/w:ins><\/w:p>/);
  person(file, 'reject');
  assert.deepEqual(texts(file), ['', '', 'z']);
  assert.ok(bo.open(file, A));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('three lines in a row, at the end of the body and in the middle', () => {
  for (const at of [2, 0]) {
    const body = P(`${MIXED}${R('a')}`) + P(R('b')) + P(`${MIXED}${R('c', '<w:b/>')}`) + SECT;
    const plain = start(body, []);
    const { d, file } = start(body);
    for (const x of [plain, { d, file }]) {
      let anchor = id(x.d, at);
      for (const t of ['one', 'two', 'three']) {
        bo.edit(x.d, after(anchor, t), A);
        anchor = x.d.ids[x.d.ids.findIndex((y) => y.id === anchor) + 1].id;
      }
    }
    const marked = docXml(file);
    assert.deepEqual(looks(settle(marked, 'accept')), looks(docXml(plain.file)), `accept at ${at}`);
    assert.deepEqual(looks(settle(marked, 'reject')), looks(bodyXml(body)), `reject at ${at}`);
    person(file, 'reject');
    reopen(file, d, d.ids.map((x) => x.id).filter((_, i) => i <= at || i > at + 3));
  }
});

test('three inserts after the same line in one list land in reverse order, all marked', () => {
  const { d, file } = start(lines('a', 'b'));
  bo.edit(d, [after(id(d, 1), 'three'), after(id(d, 1), 'two'), after(id(d, 1), 'one')], A);
  assert.deepEqual(texts(file), ['a', 'b', 'one', 'two', 'three']);
  assert.deepEqual(looks(settle(docXml(file), 'reject')), looks(bodyXml(lines('a', 'b'))));
  assert.deepEqual(looks(settle(docXml(file), 'accept')), looks(bodyXml(lines('a', 'b', 'one', 'two', 'three'))));
});

test('an insert next to a marked paragraph copies its look, never its mark', () => {
  const { d, file } = start(P(`${MIXED}${R('a')}`) + P(`${MIXED}${R('b')}`) + P(R('c')) + SECT);
  bo.edit(d, del(id(d, 0)), A);
  bo.edit(d, after(id(d, 0), 'x'), A);
  const added = /<w:p><w:pPr><w:jc w:val="center"\/><w:rPr><w:ins [^>]*\/><w:i\/><\/w:rPr><\/w:pPr><w:ins [^>]*><w:r><w:t xml:space="preserve">x<\/w:t><\/w:r><\/w:ins><\/w:p>/;
  assert.match(docXml(file), added);
});

// ---------------------------------------------------------------- what waits, and what is refused
const WAITS = /the paragraph has an earlier tracked change made by bareoffice, waiting to be accepted or rejected in Word: edit refused; other paragraphs can be edited/;

test('a paragraph with a mark of ours waits: no replace, delete or move; others stay open; a list is refused whole', () => {
  const body = () => lines('a', 'b', 'c', 'd', 'e');
  for (const [first, n] of [[(d) => rep(id(d, 1), 'B'), 1], [(d) => del(id(d, 1)), 1], [(d) => after(id(d, 0), 'new'), 1]]) {
    const { d, file } = start(body());
    bo.edit(d, first(d), A);
    const marked = id(d, n);
    const open = d.ids.map((x) => x.id).filter((x) => x !== marked);
    for (const op of [rep(marked, 'zz'), del(marked)]) refused(file, () => bo.edit(d, op, A), WAITS);
    refused(file, () => bo.edit(d, [rep(open[3], 'ok'), rep(marked, 'zz')], A), /edit 2 of 2: the paragraph has an earlier tracked change made by bareoffice/);
    bo.edit(d, rep(open[3], 'D'), A); // the handle still works
    bo.edit(d, after(marked, 'anchor is fine'), A);
  }
});

test('two edits in one list on one paragraph: the second is refused and nothing is written', () => {
  const { d, file } = start(lines('a', 'b', 'c'));
  refused(file, () => bo.edit(d, [rep(id(d, 0), 'A'), rep(id(d, 0), 'AA')], A), /edit 2 of 2: the paragraph has an earlier tracked change made by bareoffice/);
  refused(file, () => bo.edit(d, [rep(id(d, 0), 'A'), del(id(d, 0))], A), WAITS);
});

test('the old last paragraph, marked by an insert after it, waits too', () => {
  const { d, file } = start(lines('a', 'b'));
  bo.edit(d, after(id(d, 1), 'c'), A);
  refused(file, () => bo.edit(d, rep(id(d, 1), 'B'), A), WAITS);
  refused(file, () => bo.edit(d, del(id(d, 1)), A), WAITS);
});

const TRACKED = /the document has tracked changes that are not accepted or rejected yet/;
test('any mark that is not ours blocks every edit, beside our own too, with the switch on or off', () => {
  const by = (who, name = 'ins', inner = R('x')) => `<w:${name} w:id="90" w:author="${who}" w:date="2026-01-01T00:00:00Z">${inner}</w:${name}>`;
  const ours = P(by('agent:t (bareoffice)'));
  const theirs = [
    P(by('a person')), P(by('agent (bareoffice) 2')), P(by('(bareoffice)')), P(`<w:ins w:id="1">${R('x')}</w:ins>`),
    P(by('me (bareoffice)', 'moveTo')), P(`<w:r><w:rPr><w:rPrChange w:id="1" w:author="me (bareoffice)"><w:rPr/></w:rPrChange></w:rPr><w:t>x</w:t></w:r>`),
    // ours by name, but where bareoffice never writes one: a table row, the numbering, a run's look
    `<w:tbl><w:tr><w:trPr><w:ins w:id="1" w:author="me (bareoffice)"/></w:trPr><w:tc>${P(R('c'))}</w:tc></w:tr></w:tbl>`,
    P(`<w:pPr><w:numPr><w:ins w:id="1" w:author="me (bareoffice)"/></w:numPr></w:pPr>${R('x')}`),
    P('<w:r><w:rPr><w:ins w:id="1" w:author="me (bareoffice)"/></w:rPr><w:t>x</w:t></w:r>'),
    `<w:sdt><w:sdtContent><w:ins w:id="1" w:author="me (bareoffice)">${P(R('x'))}</w:ins></w:sdtContent></w:sdt>`,
  ];
  for (const settings of [ON, []]) {
    for (const mark of theirs) {
      const { d, file } = start(`${P(R('plain'))}${ours}${mark}${SECT}`, settings);
      for (const op of [rep(id(d, 0), 'x'), after(id(d, 0), 'x'), before(id(d, 0), 'x'), del(id(d, 0))]) refused(file, () => bo.edit(d, op, A), TRACKED);
    }
  }
});

test('ours may be written by any actor, and as Word writes a name back (&apos;, single quotes)', () => {
  const mark = "<w:ins w:id='7' w:author='it&apos;s me (bareoffice)'><w:r><w:t>x</w:t></w:r></w:ins>";
  const { d, file } = start(`${P(R('plain'))}${P(mark)}${SECT}`);
  bo.edit(d, rep(id(d, 0), 'other'), A);
  assert.ok([...docXml(file).matchAll(/w:id=["'](\d+)/g)].map((m) => +m[1]).every((n, i, all) => all.indexOf(n) === i && n >= 7));
});

test('move is refused whenever the switch is on', () => {
  const { d, file } = start(lines('a', 'b', 'c'));
  for (const op of ['moveAfter', 'moveBefore']) refused(file, () => bo.edit(d, { op, chunk: id(d, 0), anchor: id(d, 2) }, A), /^Error: Track Changes is on: move it in Word$/);
  refused(file, () => bo.edit(d, [rep(id(d, 1), 'B'), { op: 'moveAfter', chunk: id(d, 0), anchor: id(d, 2) }], A), /edit 2 of 2: Track Changes is on: move it in Word/);
});

const TBL = `<w:tbl><w:tr><w:tc>${P(R('in cell'))}${P(R('cell end'))}</w:tc></w:tr></w:tbl>`;
const NO_PLACE = /^Error: Track Changes is on: no paragraph that the new one can go in front of follows \(a table, or the end of a cell or box, comes next\): do it in Word$/;
const NO_NEXT = /^Error: Track Changes is on: no paragraph follows this one \(a table, or the end of the document, a cell or a box, comes next\): do it in Word$/;

test('where the marks are not proven, insert and delete are refused', () => {
  const sdt = `<w:sdt><w:sdtPr><w:richText/></w:sdtPr><w:sdtContent>${P(R('wrapped'))}</w:sdtContent></w:sdt>`;
  const body = `${P(R('before table'))}${TBL}${P(R('before sdt'))}${sdt}${P(R('last'))}${SECT}`;
  const { d, file } = start(body);
  const [beforeTable, , cellEnd, beforeSdt, wrapped, last] = d.ids.map((x) => x.id);
  for (const chunk of [beforeTable, cellEnd, beforeSdt, wrapped]) {
    refused(file, () => bo.edit(d, after(chunk, 'x'), A), NO_PLACE);
    refused(file, () => bo.edit(d, del(chunk), A), /(Track Changes is on: no paragraph follows|last paragraph in a table cell)/);
  }
  refused(file, () => bo.edit(d, del(last), A), NO_NEXT);
  refused(file, () => bo.edit(d, del(beforeTable), A), NO_NEXT);
});

test('a bookmark between the paragraph and the next one does not stand in the way', () => {
  const { d, file } = start(`${P(R('a'))}<w:bookmarkStart w:id="0" w:name="x"/><w:bookmarkEnd w:id="0"/><w:proofErr w:type="spellEnd"/>${P(R('b'))}<w:bookmarkEnd w:id="1"/>${SECT}`);
  bo.edit(d, [del(id(d, 0)), after(id(d, 1), 'c')], A);
  assert.deepEqual(texts(file), ['', 'b', 'c']);
});

test('a body with no w:sectPr: insert after its last paragraph', () => {
  const { d, file } = start(P(R('a')));
  bo.edit(d, after(id(d, 0), 'b'), A);
  assert.deepEqual(looks(settle(docXml(file), 'reject')), looks(bodyXml(P(R('a')))));
});

test('the end of the body where the old last look cannot be carried over is refused', () => {
  for (const pPr of ['<w:pPr><w:sectPr><w:pgSz w:w="1"/></w:sectPr></w:pPr>', '<w:pPr/>']) {
    const { d, file } = start(`${P(`${pPr}${R('a')}`)}${SECT}`);
    refused(file, () => bo.edit(d, after(id(d, 0), 'b'), A), NO_PLACE);
  }
});

test('the end of the body after a <w:pPr > with a space: the look is carried, and Reject All gives the old document back', () => {
  const old = `${P(`<w:pPr ><w:jc w:val="center"/></w:pPr>${R('a')}`)}${SECT}`;
  const { d, file } = start(old);
  bo.edit(d, after(id(d, 0), 'b'), A);
  const xml = docXml(file).replaceAll('<w:pPr >', '<w:pPr>'); // settle and looks know the plain spelling only
  assert.deepEqual(texts(file), ['a', 'b']);
  for (const p of looks(xml)) assert.match(p.pPr, /^<w:pPr><w:jc w:val="center"\/>/);
  assert.deepEqual(looks(settle(xml, 'reject')), looks(bodyXml(old.replace('<w:pPr >', '<w:pPr>'))));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

const HOLDS = {
  'a picture': ['<w:r><w:drawing/></w:r>', 'w:drawing'],
  'a field': [`${FC('begin')}<w:r><w:instrText>PAGE</w:instrText></w:r>${FC('end')}`, 'w:fldChar'],
  'a simple field': ['<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>', 'w:fldSimple'],
  'a footnote mark': ['<w:r><w:footnoteReference w:id="1"/></w:r>', 'w:footnoteReference'],
  'a comment': ['<w:commentRangeStart w:id="1"/><w:commentRangeEnd w:id="1"/>', 'w:commentRangeStart'],
  'a symbol': ['<w:r><w:sym w:char="F0FC"/></w:r>', 'w:sym'],
  'a citation control': ['<w:sdt><w:sdtPr><w:citation/></w:sdtPr><w:sdtContent><w:r><w:t>(1)</w:t></w:r></w:sdtContent></w:sdt>', 'w:sdt'],
  'a text box': ['<w:r><w:pict><w:txbxContent><w:p/></w:txbxContent></w:pict></w:r>', 'w:pict'],
  'half a bookmark': ['<w:bookmarkStart w:id="3" w:name="x"/>', 'w:bookmarkStart without its end'],
};
for (const [name, [inner, found]] of Object.entries(HOLDS)) {
  test(`delete of a paragraph holding ${name} is refused while the switch is on`, () => {
    const { d, file } = start(`${P(`${R('a')}${inner}`)}${P(R('b'))}${SECT}`);
    refused(file, () => bo.edit(d, del(id(d, 0)), A), new RegExp(`^Error: Track Changes is on: the paragraph holds ${found}, which bareoffice cannot strike out: do it in Word$`));
  });
}

test('delete keeps the refusals it had: a section break, the last paragraph of a cell', () => {
  const { d, file } = start(`${P(`<w:pPr><w:sectPr/></w:pPr>${R('a')}`)}<w:tbl><w:tr><w:tc>${P(R('only'))}</w:tc></w:tr></w:tbl>${P(R('b'))}${SECT}`);
  refused(file, () => bo.edit(d, del(id(d, 0)), A), /section break: delete refused/);
  refused(file, () => bo.edit(d, del(id(d, 1)), A), /last paragraph in a table cell/);
});

test('delete in a cell with a paragraph after it works, and both ways come back', () => {
  const body = `${TBL}${P(R('z'))}${SECT}`;
  const { d, file } = start(body);
  bo.edit(d, del(id(d, 0)), A);
  assert.deepEqual(looks(settle(docXml(file), 'reject')), looks(bodyXml(body)));
  assert.deepEqual(texts(file), ['', 'cell end', 'z']);
});

// ---------------------------------------------------------------- the switch off again, our marks still open
const JOINS = /the new place follows a paragraph whose end is a change waiting to be accepted or rejected in Word, and rejecting it would join the two: refused; choose another place/;

/** A document edited with the switch on, then saved by a person with the switch off. */
function switchedOff(body, ops) {
  const box = start(body);
  bo.edit(box.d, ops(box.d), A);
  const zip = readZip(fs.readFileSync(box.file));
  fs.writeFileSync(box.file, replaceEntry(zip, 'word/settings.xml', Buffer.from('<w:settings/>')));
  const d = bo.open(box.file, A);
  assert.equal(d.trackChanges, false);
  return { ...box, d };
}

test('switch off, marks open: marked paragraphs wait, others are edited without marks', () => {
  const { d, file } = switchedOff(lines('a', 'b', 'c', 'd', 'e'), (x) => [rep(id(x, 1), 'B'), del(id(x, 3))]);
  refused(file, () => bo.edit(d, rep(id(d, 1), 'x'), A), WAITS);
  refused(file, () => bo.edit(d, del(id(d, 3)), A), WAITS);
  refused(file, () => bo.edit(d, { op: 'moveAfter', chunk: id(d, 1), anchor: id(d, 4) }, A), WAITS);
  const marks = () => (docXml(file).match(/<w:(ins|del) /g) ?? []).length;
  const had = marks();
  bo.edit(d, [rep(id(d, 0), 'A'), after(id(d, 3), 'new'), { op: 'moveAfter', chunk: id(d, 2), anchor: id(d, 4) }], A);
  assert.equal(marks(), had);
  assert.deepEqual(texts(file), ['A', 'B', '', 'new', 'e', 'c']);
});

test('switch off: nothing goes where Reject All would join it to the old last paragraph', () => {
  const { d, file } = switchedOff(lines('a', 'b'), (x) => [after(id(x, 1), 'n2'), after(id(x, 1), 'n1')]);
  const [a, b, n1, n2] = d.ids.map((x) => x.id);
  for (const op of [after(b, 'x'), before(n1, 'x'), after(n1, 'x'), before(n2, 'x'), { op: 'moveAfter', chunk: a, anchor: b }, { op: 'moveBefore', chunk: a, anchor: n2 }]) {
    refused(file, () => bo.edit(d, op, A), JOINS);
  }
  bo.edit(d, [before(a, 'w'), before(b, 'x'), after(n2, 'y')], A);
  assert.deepEqual(looks(settle(docXml(file), 'reject')), looks(bodyXml(lines('w', 'a', 'x', 'b', 'y'))));
});

test('switch off: the old last paragraph with words of ours added still keeps its own, so nothing goes after it', () => {
  const { d, file } = switchedOff(lines('a', 'b'), (x) => [rep(id(x, 1), 'b c'), after(id(x, 1), 'n')]);
  refused(file, () => bo.edit(d, after(id(d, 1), 'x'), A), JOINS);
});

const MARK = (name, id) => `<w:pPr><w:rPr><w:${name} w:id="${id}" w:author="q (bareoffice)"/></w:rPr></w:pPr>`;
test('switch off: a marker standing between two paragraphs does not hide what joins them', () => {
  const { d, file } = start(`${P(`${MARK('ins', 1)}${R('a')}`)}<w:commentRangeStart w:id="5"/><w:permStart w:id="6"/>${P(R('z'))}${SECT}`, []);
  refused(file, () => bo.edit(d, before(id(d, 1), 'x'), A), JOINS);
});

test('what a mark does to the next paragraph stops at a table', () => {
  const table = `<w:tbl><w:tr><w:tc>${P(R('c'))}</w:tc></w:tr></w:tbl>`;
  for (const name of ['ins', 'del']) {
    const { d, file } = start(`${P(`${MARK(name, 1)}${R('a')}`)}${table}${P(R('z'))}${SECT}`, []);
    bo.edit(d, [before(id(d, 2), 'x'), del(id(d, 2))], A);
    assert.deepEqual(texts(file), ['a', 'c', 'x']);
  }
});

test('the end rule is not used on a last paragraph whose mark is already one of ours', () => {
  const { d, file } = start(`${P(R('a'))}${P(`${MARK('ins', 1)}${R('b')}`)}${SECT}`);
  refused(file, () => bo.edit(d, after(id(d, 1), 'x'), A), NO_PLACE);
});

test('switch off: next to a paragraph added in the middle there is nothing to join', () => {
  const { d, file } = switchedOff(lines('a', 'b', 'c'), (x) => after(id(x, 0), 'n'));
  bo.edit(d, after(id(d, 1), 'x'), A);
  assert.deepEqual(looks(settle(docXml(file), 'reject')), looks(bodyXml(lines('a', 'x', 'b', 'c'))));
  assert.deepEqual(texts(file), ['a', 'n', 'x', 'b', 'c']);
});

test('switch off: an added empty line after an empty last line still counts as joined to it', () => {
  const { d, file } = switchedOff(`${P(R('a'))}${P('')}${SECT}`, (x) => after(id(x, 1), ''));
  refused(file, () => bo.edit(d, after(id(d, 1), 'x'), A), JOINS);
});

test('switch off: the paragraph under a struck-out one is not removed or moved away when nothing follows it', () => {
  const body = `${P(R('a'))}${P(R('b'))}${P(R('c'))}${SECT}`;
  const { d, file } = switchedOff(body, (x) => del(id(x, 1)));
  const why = /the paragraph above is struck out and waits to be accepted or rejected in Word, and no paragraph follows this one: refused/;
  refused(file, () => bo.edit(d, del(id(d, 2)), A), why);
  refused(file, () => bo.edit(d, { op: 'moveBefore', chunk: id(d, 2), anchor: id(d, 0) }, A), why);
  bo.edit(d, del(id(d, 0)), A);
});

// ---------------------------------------------------------------- the trail
test('a crash between the ledger line and the file of a tracked edit: the next open logs it, verify is ok', () => {
  const { d, file } = start(lines('a', 'b', 'c'));
  const rename = fs.renameSync;
  fs.renameSync = () => { throw new Error('no'); };
  try { assert.throws(() => bo.edit(d, del(id(d, 1)), A), /edit is logged but the file could not be written/); } finally { fs.renameSync = rename; }
  assert.equal(bo.verify(file).ok, false);
  const again = bo.open(file, A);
  assert.deepEqual(again.ids.map((x) => x.id), d.ids.map((x) => x.id));
  assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'delete', 'outside', 'open']);
  assert.deepEqual(texts(file), ['a', 'b', 'c']);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('a ledger line has the same fields as ever', () => {
  const fields = (settings) => {
    const { d, file } = start(lines('a', 'b', 'c'), settings);
    bo.edit(d, [rep(id(d, 0), 'A'), del(id(d, 1))], A);
    return logLines(file).map((l) => [Object.keys(l), l.changes.map((c) => Object.keys(c))]);
  };
  assert.deepEqual(fields(ON), fields([]));
});

const BY = { author: 'agent:t', date: '2026-01-02T03:04:05Z' };

test('whole words are marked: at the start, the end and both sides of a word, never half a character', () => {
  for (const [old, next, struck, added] of [
    ['a cat sat', 'a cats sat', 'cat', 'cats'], ['a cat sat', 'a bcat sat', 'cat', 'bcat'], ['a cat sat', 'a cot sat', 'cat', 'cot'],
    ['cat', 'cats', 'cat', 'cats'], ['cats', 'cat', 'cats', 'cat'], ['a cat', 'a big cat', null, 'big '], ['a 𝐀𝐁 b', 'a 𝐀𝐂 b', '𝐀𝐁', '𝐀𝐂'],
    ['say 中文 now', 'say 中国 now', '文', '国'], ['.cat.', 'AcatB', '.cat.', 'AcatB'], ['abc def', 'abX Yef', 'abc|def', 'abX'], ['one two', 'one-two', ' ', '-'],
  ]) {
    const xml = bodyXml(P(R(old)));
    const marked = replaceText(xml, paragraphs(xml)[0], next, BY);
    const words = (tag) => [...marked.matchAll(new RegExp(`<w:${tag} [^>]*>([^<]*)</w:${tag}>`, 'g'))].map((m) => m[1]).join('|');
    assert.deepEqual([words('delText'), /<w:ins [\s\S]*?<\/w:ins>/.exec(marked)?.[0].replace(/<[^>]*>/g, '')], [struck ?? '', added], `${old} -> ${next}`);
  }
});

// ---------------------------------------------------------------- random paragraphs of mixed look, random replaces
test('property: whatever the replace, accept all is the plain edit and reject all is the old paragraph', () => {
  let seed = 7;
  const rand = (n) => { seed = (seed * 48271) % 2147483647; return seed % n; };
  const pick = (list) => list[rand(list.length)];
  const WORDS = ['cat', 'sat', 'the', 'mat', 'Tuesday', 'a', '12', '&amp;', '&lt;', '.', ',', ' ', ' ', ' ', '  ', '😀', '中文', "n't", 'é'];
  const LOOKS = ['', '<w:b/>', '<w:i/>', '<w:color w:val="FF0000"/>'];
  const piece = () => Array.from({ length: 1 + rand(5) }, () => pick(WORDS)).join('');
  const run = () => {
    const rPr = pick(LOOKS);
    const extra = pick(['', '', '', '<w:tab/>', '<w:br/>', '<w:noBreakHyphen/>', '<w:lastRenderedPageBreak/>']);
    const t = () => `<w:t xml:space="preserve">${piece()}</w:t>`;
    return `<w:r w:rsidR="00AB">${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}${t()}${extra}${rand(3) ? '' : t()}</w:r>`;
  };
  const wrap = (x) => pick([x, x, x, `<w:hyperlink r:id="r1">${x}</w:hyperlink>`, `<w:smartTag w:element="e">${x}</w:smartTag>`,
    `<w:sdt><w:sdtPr><w:richText/></w:sdtPr><w:sdtContent>${x}</w:sdtContent></w:sdt>`, `<w:bookmarkStart w:id="4" w:name="b"/>${x}<w:bookmarkEnd w:id="4"/>`,
    `<w:commentRangeStart w:id="2"/>${x}<w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="2"/></w:r>`, `<w:proofErr w:type="spellStart"/>${x}`,
    `${x}<w:r><w:footnoteReference w:id="1"/></w:r>`]);
  let made = 0;
  for (let n = 0; n < 4000; n += 1) {
    const body = `<w:p w14:paraId="1">${Array.from({ length: 1 + rand(4) }, () => wrap(run())).join('')}</w:p>`;
    const xml = bodyXml(body);
    const [p] = paragraphs(xml);
    let next = p.text;
    for (let k = 1 + rand(3); k; k -= 1) {
      const at = rand(next.length + 1);
      next = next.slice(0, at) + pick(['', 'dog', ' big ', 's', 'Thurs', '\t', '&', '😀', ' ']) + next.slice(at + rand(8));
    }
    let plain;
    try { plain = replaceText(xml, p, next); } catch (e) {
      assert.throws(() => replaceText(xml, p, next, BY), { message: e.message });
      continue;
    }
    if (plain === xml) continue;
    made += 1;
    const marked = replaceText(xml, p, next, BY);
    const why = `${body}\n-> ${JSON.stringify(next)}\n${marked}`;
    assert.ok(soundTags(marked), why);
    assert.equal(paragraphs(marked)[0].text, next, why);
    assert.deepEqual(looks(settle(marked, 'accept')), looks(plain), why);
    assert.deepEqual(looks(settle(marked, 'reject')), looks(xml), why);
  }
  assert.ok(made > 1000, `only ${made} replaces were made`);
});
