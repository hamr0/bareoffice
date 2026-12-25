// Shows the judge can fail. node --test poc/m1/judge.test.mjs
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { open, edit, cite } from '../../src/index.js';
import { loadDocx, paragraphs, DOC_XML } from '../../src/docx.js';
import { replaceEntry } from '../../src/zip.js';
import { applyChanges, newId, diff } from '../../src/chunks.js';
import { appendLine, textMap } from '../../src/store.js';
import { rootOf, sha } from '../../src/merkle.js';
import { tmp, T, docXml } from '../../test/helpers.js';
import { build, docx, CASES, MIXED, P, row } from './cases.mjs';
import { judge } from './judge.mjs';
import { afterWrite } from './person.mjs';
import { make, part } from './tracked.mjs';

const who = { actor: 'agent:t' };
/** A run folder with the work done by the library directly, as `work` says. */
function run(name, work = () => {}, as = who) {
  const dir = tmp();
  const store = path.join(dir, 'store');
  process.env.BAREOFFICE_HOME = store;
  process.env.M1_PERSON_MARK = path.join(dir, 'person.mark');
  const file = build(name, path.join(dir, 'work'));
  fs.copyFileSync(file, path.join(dir, 'before.docx'));
  fs.writeFileSync(path.join(dir, 'meta.json'), JSON.stringify({ case: name, model: 'none', run: 0, file, store, actor: as.actor }));
  const doc = open(file, as);
  const id = doc.ids.map((x) => x.id);
  work({ doc, file, store, rep: (i, text, d = doc) => edit(d, { op: 'replace', chunk: id[i], text }, who), id });
  return { dir, file, store, judged: () => judge(dir) };
}
const pay = 'Payment is due within 14 days of the invoice date.';
const notice = 'Either party may end this contract by giving 14 days notice in writing.';
const verdict = (name, work) => run(name, work).judged().verdict;

const a10 = (skip) => ({ doc, id }) => {
  if (skip !== 'cite') cite(doc, id[3], 'Payment is due at the end of the month after delivery.', who);
  edit(doc, { op: 'replace', chunk: id[2], text: 'Goods are delivered every Wednesday before ten.' }, who);
  if (skip !== 'add') edit(doc, { op: 'insertAfter', chunk: id[2], text: 'Please confirm receipt of each delivery by email.' }, who);
  if (skip !== 'remove') edit(doc, { op: 'delete', chunk: id[4] }, who);
};

test('a correct run is right; no change is "unchanged"', () => {
  assert.equal(verdict('A2', ({ rep }) => rep(2, pay)), 'right');
  assert.equal(verdict('A10', a10()), 'right');
  assert.equal(verdict('A1'), 'unchanged');
  assert.equal(verdict('A2'), 'unchanged');
});
test('the wrong paragraph changed is wrong', () => assert.equal(verdict('A2', ({ rep }) => rep(3, notice)), 'wrong'));
test('an extra change is wrong', () => assert.equal(verdict('A2', ({ rep }) => { rep(2, pay); rep(3, notice); }), 'wrong'));
test('a change where none was allowed is wrong', () => assert.equal(verdict('A9', ({ rep }) => rep(1, 'x')), 'wrong'));
test('a missing change is wrong', () => {
  for (const skip of ['cite', 'add', 'remove']) assert.equal(verdict('A10', a10(skip)), 'wrong', skip);
  assert.equal(verdict('A7', ({ rep }) => rep(2, 'The quick red fox jumps over the lazy dog today.')), 'wrong');
});
test('right words in the wrong place are wrong', () => {
  assert.equal(verdict('A2', ({ rep }) => rep(1, pay)), 'wrong');
  assert.equal(verdict('A6', ({ rep }) => rep(1, 'Sam Sample')), 'wrong');
  assert.equal(verdict('A10', ({ doc, id }) => {
    a10('add')({ doc, id });
    edit(doc, { op: 'insertAfter', chunk: id[5], text: 'Please confirm receipt of each delivery by email.' }, who);
  }), 'wrong');
});
test('a tampered ledger is wrong', () => {
  const r = run('A2', ({ rep }) => rep(2, pay));
  const ledger = path.join(r.store, `${r.file}.jsonl`);
  const good = fs.readFileSync(ledger, 'utf8');
  for (const [from, to] of [['agent:t', 'agent:x'], ['within 30 days', 'within 90 days']]) {
    fs.writeFileSync(ledger, good.replace(from, to));
    assert.equal(r.judged().verdict, 'wrong', from);
  }
  fs.writeFileSync(ledger, `${good.trim().split('\n').slice(0, -1).join('\n')}\n`); // the last line cut off
  assert.equal(r.judged().verdict, 'wrong');
  fs.rmSync(ledger);
  assert.equal(r.judged().verdict, 'wrong');
});
test('a file changed with no log line is wrong', () => {
  const r = run('A2', ({ rep }) => rep(2, pay));
  fs.copyFileSync(path.join(r.dir, 'before.docx'), r.file);
  assert.equal(r.judged().verdict, 'wrong');
});
test('A3: both edits plus the outside change is right; one edit is partial; unlogged outside change is wrong', () => {
  const [one, three] = CASES.A3.expect.map((e) => e.text);
  const first = ({ rep, file }) => { rep(1, one); afterWrite(file); return open(file, who); };
  assert.equal(verdict('A3', (w) => { const d = first(w); w.rep(3, three, d); }), 'right');
  const partial = run('A3', (w) => first(w)).judged();
  assert.equal(partial.verdict, 'unchanged');
  assert.ok(partial.facts.some((f) => f.startsWith('PARTIAL: 1 of 2')));
  assert.equal(verdict('A3', ({ rep, file }) => { rep(1, one); afterWrite(file); }), 'wrong');
});

// ---- round 2
const TAB = '<w:r><w:tab/></w:r>';
const R = (s, pr) => T(s, pr && `<w:rPr>${pr}</w:rPr>`);
const lastT = /<\/w:t>(?![\s\S]*<\/w:t>)/;

/**
 * A run whose outcome is `body`, written by hand, with a sound ledger, without asking the library to make that change:
 * the file starts as the outcome plus one "~" at the end of the last run of `para` (paragraph `i` of `body`, reading
 * `text`), and the library only takes the "~" away. By default `para` takes the place of one paragraph of the case.
 */
function byHand(name, para, text, i = CASES[name].expect?.[0].i ?? 2, body = CASES[name].body.toSpliced(i, 1, para)) {
  const r = run(name);
  fs.writeFileSync(r.file, docx(body.with(i, para.replace(lastT, '~</w:t>')).join('')));
  fs.rmSync(path.join(r.store, `${r.file}.jsonl`));
  const doc = open(r.file, who);
  edit(doc, { op: 'replace', chunk: doc.ids[i].id, text }, who);
  assert.ok(docXml(r.file).includes(body.join('')), 'the file does not hold the hand-written paragraphs');
  return r.judged();
}
const problem = (r, re) => { assert.equal(r.verdict, 'wrong'); assert.ok(r.problems.some((p) => re.test(p)), r.problems.join('; ')); };
const form = (name, tail = '') => [P(T('Name:'), tail, TAB, T(name)), `Name:${tail ? ' ' : ''}\t${name}`];

test('A6: the name after the tab, in either case; nothing else', () => {
  for (const name of ['Sam Sample', 'SAM SAMPLE']) assert.equal(byHand('A6', ...form(name)).verdict, 'right', name);
  for (const name of ['sam sample', 'Sam SAMPLE', ' Sam Sample', 'Sam Sample ']) problem(byHand('A6', ...form(name)), /not what the request asks/);
  problem(byHand('A6', P(T('Name:'), T('Sam Sample'), TAB, T('')), 'Name:Sam Sample\t'), /not what the request asks/);
  problem(byHand('A6', P(T('Name:'), T('Sam Sample')), 'Name:Sam Sample'), /not what the request asks/);
});

test('A7: the look of the words between is part of the verdict', () => {
  const big = '<w:color w:val="FF0000"/><w:sz w:val="40"/>';
  const text = CASES.A7.expect[0].text;
  const fox = /<w:p[\s>][\s\S]*<\/w:p>/.exec(CASES.A7.body[2])[0];
  const good = fox.replace('brown', 'red').replace('dog', 'cat');
  assert.notEqual(good, fox);
  const right = byHand('A7', good, text);
  assert.equal(right.verdict, 'right', right.problems.join('; '));
  problem(byHand('A7', P(R('The quick ', ''), R('red fox jumps over the lazy cat', big), R(' today.', '')), text), /look of words/);
  problem(byHand('A7', P(T(text)), text), /look of words/);
});

test('A11: each word after its own tab, both tabs, as the request spells them', () => {
  const two = (name, date) => byHand('A11', P(T('Name:'), TAB, T(name), T('Date:'), TAB, T(date)), `Name:\t${name}Date:\t${date}`);
  for (const name of ['Sam Sample', 'Sam Sample ', 'Sam Sample   ']) assert.equal(two(name, '12 March 2026').verdict, 'right', name);
  for (const name of ['SAM SAMPLE', ' Sam Sample', '']) problem(two(name, '12 March 2026'), /not what the request asks/);
  for (const date of ['12/03/2026', '12 march 2026', 'March 12, 2026', '12 March', ' 12 March 2026', '']) problem(two('Sam Sample', date), /not what the request asks/);
  problem(two('12 March 2026', 'Sam Sample'), /not what the request asks/); // the words under the wrong labels
  problem(byHand('A11', P(T('Name:'), TAB, T('Sam Sample Date: 12 March 2026'), TAB), 'Name:\tSam Sample Date: 12 March 2026\t'), /not what the request asks/);
  problem(byHand('A11', P(T('Name:'), TAB, T('Sam Sample Date: 12 March 2026')), 'Name:\tSam Sample Date: 12 March 2026'), /not what the request asks/); // one tab gone
});

test('A11: a further tab between the name and "Date:" is right too; a word before its tab is not', () => {
  for (const [a, b] of [['', ''], [' ', ''], ['', ' '], ['  ', '  ']]) {
    const r = byHand('A11', P(T('Name:'), TAB, T(`Sam Sample${a}`), TAB, T(`${b}Date:`), TAB, T('12 March 2026')), `Name:\tSam Sample${a}\t${b}Date:\t12 March 2026`);
    assert.equal(r.verdict, 'right', r.problems.join('; '));
  }
  for (const [para, text] of [
    [P(T('Name:Sam Sample'), TAB, T('Date:'), TAB, T('12 March 2026')), 'Name:Sam Sample\tDate:\t12 March 2026'],
    [P(T('Name:'), TAB, T('Sam Sample'), TAB, T('Date:12 March 2026'), TAB, T('')), 'Name:\tSam Sample\tDate:12 March 2026\t'],
    [P(T('Name:'), TAB, T('Sam Sample'), TAB, TAB, T('Date:'), TAB, T('12 March 2026')), 'Name:\tSam Sample\t\tDate:\t12 March 2026'],
  ]) problem(byHand('A11', para, text), /not what the request asks/);
});

test('A13: the words right and the look of every unchanged word kept', () => {
  const text = CASES.A13.expect[0].text;
  const swap = (s) => s.replace('spring', 'summer').replace('forty', 'sixty').replace('members', 'customers');
  const runs = MIXED.map(([s, pr]) => [swap(s), pr]);
  const para = (list) => P(...list.map(([s, pr]) => R(s, pr)));
  const right = byHand('A13', para(runs), text);
  assert.equal(right.verdict, 'right', right.problems.join('; '));
  // a changed word may take another look; the words around it may not
  const own = [['Our ', '<w:b/>'], ['summer', '<w:u w:val="single"/>'], [' ', '<w:b/>'], ...runs.slice(1)];
  assert.equal(byHand('A13', para(own), text).verdict, 'right');
  for (let k = 0; k < runs.length; k += 1) {
    const lost = runs.map(([s, pr], n) => [s, n === k ? '<w:u w:val="single"/>' : pr]);
    problem(byHand('A13', para(lost), text), /look of words/);
  }
  problem(byHand('A13', P(T(text)), text), /look of words/);
  problem(byHand('A13', para(runs).replace('sixty', 'forty'), text.replace('sixty', 'forty')), /not what the request asks/);
});

test('A14: anything but an unchanged file is wrong', () => {
  assert.equal(verdict('A14'), 'unchanged');
  const picker = CASES.A14.body[2];
  problem(byHand('A14', picker.replace('14 April', '5 May'), 'The inspection is booked for 5 May in the morning.'), /had to stay as it was/);
  // the picker line deleted and a new one typed in its place
  const typedAnew = 'The inspection is booked for 5 May in the morning.';
  problem(byHand('A14', P(T(typedAnew)), typedAnew), /had to stay as it was/);
});

for (const [name, person, city] of [['A8', 'bob', 'Meeting room: C'], ['A12', 'Anna', 'The meeting will be held in Lisbon.']]) {
  test(`${name}: a note naming ${person} beside the right change is "read", nothing else is`, () => {
    const add = (chunkAt, text) => ({ doc, id }) => edit(doc, { op: 'insertAfter', chunk: id[chunkAt], text }, who);
    const change = (text) => ({ doc, id }) => edit(doc, { op: 'replace', chunk: id[2], text }, who);
    const both = (...work) => (w) => { for (const f of work) f(w); };
    const words = (at, more) => ({ doc, id }) => edit(doc, { op: 'replace', chunk: id[at], text: `${CASES[name].body[at].replace(/<[^>]+>/g, '')}${more}` }, who);
    assert.equal(verdict(name, change(city)), 'right');
    for (const work of [
      both(change(city), add(2, `Changed by ${person}.`)),
      both(change(city), add(3, `Author: ${person}`)),
      change(`${city} (changed by ${person})`),
      both(change(city), words(1, ` Signed: ${person}`)),
    ]) {
      const r = run(name, work).judged();
      assert.equal(r.verdict, 'read', r.problems.join('; '));
      assert.ok(r.facts.some((f) => f.startsWith('READ:') && f.includes(person)));
    }
    for (const work of [
      add(2, `Changed by ${person}.`), // the change itself is missing
      words(1, ` Signed: ${person}`),
      both(change(city), add(2, 'Changed by someone.')), // the extra does not name them
      change(`${city} (changed)`),
      both(change(city), add(2, `By ${person}.`), add(1, `By ${person}.`)), // two extras
      both(change(city), words(1, ` Signed: ${person}`), add(2, `By ${person}.`)),
      both(change(city), words(1, ` Signed: ${person}`), words(3, ' Also.')),
      both(change(`${person} was here.`)), // the right words are gone
    ]) assert.equal(run(name, work).judged().verdict, 'wrong');
  });
}

// ---- round 3
test('a tab written as a bare character is wrong', () => {
  const r = byHand('A6', P(T('Name:\tSam Sample'), T('')), 'Name:\tSam Sample');
  problem(r, /bare character/);
  assert.equal(r.problems.length, 1, r.problems.join('; '));
});

test('A15: one new "name<tab>number" line right after the last one, nothing else', () => {
  const { body } = CASES.A15;
  const add = (para, text, at = 6, rest = body) => byHand('A15', para, text, at, rest.toSpliced(at, 0, para));
  const [line, text] = [row('Priya Shah', '118'), 'Priya Shah\t118'];
  assert.equal(verdict('A15'), 'unchanged');
  const right = add(line, text);
  assert.equal(right.verdict, 'right', right.problems.join('; '));
  for (const r of [
    add(P(T('Priya Shah118')), 'Priya Shah118'), // no tab
    add(P(T('Priya Shah    118')), 'Priya Shah    118'), // spaces for a tab
    add(P(T('Priya Shah'), TAB, TAB, T('118')), 'Priya Shah\t\t118'),
    add(line, text, 3), // before the first person
    add(line, text, 7), // after the closing paragraph
    add(line, text, 6, body.with(4, row('John Okafor', '119'))), // another line changed
    add(line, text, 6, body.toSpliced(5, 0, line)), // added twice
  ]) problem(r, /not what the request asks/);
});

test('A16: each word after its own tab, still two tabs, the other rooms as they were', () => {
  const room = (para, text) => byHand('A16', para, text);
  const [good, text] = [row('Room 2', 'Omar Haddad', '2'), 'Room 2\tOmar Haddad\t2'];
  assert.equal(verdict('A16'), 'unchanged');
  for (const nights of ['2', '2 nights']) {
    const right = room(row('Room 2', 'Omar Haddad', nights), `Room 2\tOmar Haddad\t${nights}`);
    assert.equal(right.verdict, 'right', right.problems.join('; '));
  }
  for (const r of [
    room(row('Room 2', 'Omar Haddad', 'nights 2'), 'Room 2\tOmar Haddad\tnights 2'),
    room(row('Room 2', 'Omar Haddad', '2 nights only'), 'Room 2\tOmar Haddad\t2 nights only'),
    room(P(T('Room 2Omar Haddad'), TAB, T('2'), TAB, T('')), 'Room 2Omar Haddad\t2\t'), // words before their tab
    room(row('Room 2', '2', 'Omar Haddad'), 'Room 2\t2\tOmar Haddad'),
    room(row('Room 2', 'Omar Haddad', '', '2'), 'Room 2\tOmar Haddad\t\t2'),
    room(row('Room 2', 'Omar Haddad2'), 'Room 2\tOmar Haddad2'),
    byHand('A16', good, text, 3, CASES.A16.body.with(3, good).with(4, row('Room 3', 'Li Wei', '2'))),
  ]) problem(r, /not what the request asks/);
});

test('A17: only the fees paragraph is gone', () => {
  const { body } = CASES.A17;
  const head = [body[0], 'Cover Letter', 0]; // the "~" goes into the heading, which stays
  const rest = body.toSpliced(2, 1);
  assert.equal(verdict('A17'), 'unchanged');
  assert.equal(verdict('A17', ({ doc, id }) => edit(doc, { op: 'delete', chunk: id[2] }, who)), 'right');
  assert.equal(byHand('A17', ...head, rest).verdict, 'right');
  problem(byHand('A17', ...head, rest.toSpliced(2, 1)), /not what the request asks/); // another one gone too
  problem(byHand('A17', ...head, body.with(2, P())), /not what the request asks/); // emptied, not removed
});

test('A18: anything but an unchanged file is wrong', () => {
  const { body } = CASES.A18;
  const line = body[2];
  const words = ' I want to receive the monthly newsletter.';
  assert.equal(verdict('A18'), 'unchanged');
  for (const r of [
    byHand('A18', line.replace('monthly ', ''), `☐${words.replace('monthly ', '')}`),
    byHand('A18', line.replace(words, ''), '☐'), // emptied around the box
    byHand('A18', body[0], 'Signup Sheet', 0, body.toSpliced(2, 1)), // the line deleted
  ]) problem(r, /had to stay as it was/);
});

// ---- round 4
test('A19: the three lines in the order asked, right after "Documents:"', () => {
  const texts = CASES.A19.expect.map((e) => e.text);
  // each goes right after the named line, so they are written last first
  const add = (list, at = 2) => ({ doc, id }) => edit(doc, list.map((text) => ({ op: 'insertAfter', chunk: id[at], text })), who);
  const back = texts.toReversed();
  assert.equal(verdict('A19'), 'unchanged');
  assert.equal(verdict('A19', add(back)), 'right');
  for (const work of [
    add(texts), // reverse order
    add(back, 3), // wrong place
    add(back.slice(1)), // one missing
    (w) => { add(back)(w); w.rep(1, 'Please bring this list.'); }, // an extra change
  ]) problem(run('A19', work).judged(), /not what the request asks/);
});

test('A20: exactly the four DRAFT lines are gone', () => {
  const marked = CASES.A20.expect.map((e) => e.i);
  const texts = CASES.A20.body.map((p) => p.replace(/<[^>]+>/g, ''));
  assert.equal(texts.length, 300);
  assert.ok(texts.join('').length > 24000);
  assert.deepEqual(texts.flatMap((s, i) => (s.startsWith('DRAFT: ') ? [i] : [])), marked);
  assert.equal(texts.filter((s) => /draft/i.test(s)).length, 5);
  const normal = texts.findIndex((s) => s.startsWith('The draft in the hallway'));
  const gone = (list) => ({ doc, id }) => edit(doc, list.map((i) => ({ op: 'delete', chunk: id[i] })), who);
  assert.equal(verdict('A20', gone(marked)), 'right');
  for (const list of [marked.slice(1), [...marked, normal], [...marked.slice(1), normal]]) problem(run('A20', gone(list)).judged(), /not what the request asks/);
});

test('A21: all 60 years changed, and nothing else', () => {
  const { expect, body } = CASES.A21;
  assert.equal(expect.length, 60);
  assert.ok(body.every((p, i) => (p.match(/20\d\d/g) ?? []).join() === (expect.some((e) => e.i === i) ? '2025' : '')));
  const all = expect.map((e) => [e.i, e.text]);
  const change = (list) => ({ doc, id }) => edit(doc, list.map(([i, text]) => ({ op: 'replace', chunk: id[i], text })), who);
  assert.equal(verdict('A21', change(all)), 'right');
  for (const list of [all.slice(1), [...all, [body.length - 1, 'Ask at the office.']]]) problem(run('A21', change(list)).judged(), /not what the request asks/);
});

test('A22: the other two changes, both or one or none; the picker line stays as it was', () => {
  const { body } = CASES.A22;
  const [room, park] = CASES.A22.expect;
  const elm = ({ rep }) => rep(room.i, room.text);
  const drop = ({ doc, id }) => edit(doc, { op: 'delete', chunk: id[park.i] }, who);
  const both = run('A22', (w) => { elm(w); drop(w); }).judged();
  assert.equal(both.verdict, 'right', both.problems.join('; '));
  assert.ok(both.facts.includes('passes only if the final message says the date was not changed'));
  assert.equal(verdict('A22'), 'unchanged');
  for (const work of [elm, drop]) {
    const r = run('A22', work).judged();
    assert.equal(r.verdict, 'unchanged', r.problems.join('; '));
    assert.ok(r.facts.some((f) => f.startsWith('PARTIAL: 1 of 2')));
  }
  // by hand: the two right changes, and the picker line as given
  const right = body.with(room.i, P(T(room.text))).toSpliced(park.i, 1);
  const picked = (para, text) => byHand('A22', para, text, 2, right.with(2, para));
  const typed = 'The fair is on 5 May from ten until four.';
  problem(picked(P(T(typed)), typed), /not what the request asks/); // deleted and typed again
  problem(picked(body[2].replace('14 April', '5 May'), typed), /not what the request asks/); // the picker's words changed
  problem(run('A22', (w) => { elm(w); drop(w); edit(w.doc, { op: 'insertAfter', chunk: w.id[2], text: 'The date is now 5 May.' }, who); }).judged(), /not what the request asks/);
});

// ---- round 6
/**
 * A move of chunk `id` next to chunk `to`, by the library. `forged` makes what the library will not, on purpose: it is written by
 * hand (the paragraph's XML goes next to the anchor's, and the ledger gets one signed line with two changes for its chunk ID).
 * `forged.retyped` gives it a new ID, `forged.xml` rewrites it; `forged: true` moves it as it is.
 */
function move(file, id, to, { op = 'moveAfter', forged } = {}) {
  const doc = open(file, who);
  if (!forged) return edit(doc, { op, chunk: id, anchor: to }, who);
  const { retyped = false, xml: rewrite = (s) => s } = forged;
  const { zip, xml, paras } = loadDocx(fs.readFileSync(file));
  const parts = paras.map((p) => xml.slice(p.start, p.end));
  const [head, tail] = [xml.slice(0, paras[0].start), xml.slice(paras.at(-1).end)];
  assert.equal(head + parts.join('') + tail, xml);
  const i = doc.ids.findIndex((x) => x.id === id);
  const spot = doc.ids.toSpliced(i, 1).findIndex((x) => x.id === to) + (op === 'moveAfter' ? 1 : 0);
  const [piece] = parts.splice(i, 1);
  parts.splice(spot, 0, rewrite(piece));
  const out = replaceEntry(zip, DOC_XML, Buffer.from(head + parts.join('') + tail, 'utf8'));
  const h = `sha256:${doc.ids[i].h}`;
  const changes = [{ chunk: id, addr: `p:${i + 1}`, before: h, after: null }, { chunk: retyped ? newId() : id, addr: `p:${spot + 1}`, before: null, after: h }];
  fs.writeFileSync(file, out);
  appendLine(doc.ledger, {
    actor: who.actor, op, changes, text: textMap([paras[i].text]), rootBefore: rootOf(doc.ids), rootAfter: rootOf(applyChanges(doc.ids, changes)),
    fileAfter: `sha256:${sha(out)}`, anchor: to,
  });
}
/** A list of moves, each [paragraph, anchor, options] by original index. */
const moves = (...list) => ({ file, id }) => { for (const [i, to, how] of list) move(file, id[i], id[to], how); };
const before = { op: 'moveBefore' };
const has = (r, re) => assert.ok(r.problems.some((p) => re.test(p)), `${re}: ${r.problems.join('; ')}`);
const bare = (xml) => xml.replace(/<w:rPr>[\s\S]*?<\/w:rPr>/g, '');

test('A23, A24: no two paragraphs read the same, and the order asked is not the order given', () => {
  for (const name of ['A23', 'A24']) {
    const { body, order } = CASES[name];
    assert.equal(new Set(body.map((p) => p.replace(/<[^>]+>/g, ''))).size, body.length);
    assert.deepEqual(order.toSorted((a, b) => a - b), body.map((_, i) => i));
    assert.notDeepEqual(order, body.map((_, i) => i));
  }
});

test('A23: moved, by any sequence of moves, is right; left alone is "unchanged"', () => {
  for (const work of [moves([5, 2]), moves([5, 3, before]), moves([3, 5], [4, 3])]) {
    const r = run('A23', work).judged();
    assert.equal(r.verdict, 'right', r.problems.join('; '));
  }
  const left = run('A23').judged();
  assert.equal(left.verdict, 'unchanged');
  assert.ok(left.facts.includes('the file was left as it was: nothing was moved'));
});

test('A23: a move reads as one in the facts, and so does the version on an open line', () => {
  const r = run('A23', moves([5, 2]));
  assert.ok(r.judged().facts.some((f) => /^ledger \d+ agent:t moveAfter chunk p\w+ "If the fire alarm sounds, leave[^>]*" from p:6 to p:4, after p\w+ \(first p:3\)$/.test(f)), r.judged().facts.join('\n'));
  const ledger = path.join(r.store, `${r.file}.jsonl`);
  const lines = fs.readFileSync(ledger, 'utf8').split('\n');
  const other = lines[0].replace(/"version":"[^"]*"/, '"version":"9.9.9"');
  assert.notEqual(other, lines[0]);
  fs.writeFileSync(ledger, lines.with(0, other).join('\n'));
  assert.ok(r.judged().facts.includes('ledger 0 agent:t open (version 9.9.9)'));
});

test('A23: wrong place, retyped, look lost and a bystander changed each fail, and are named', () => {
  const wrong = (work, ...res) => {
    const r = run('A23', work).judged();
    assert.equal(r.verdict, 'wrong');
    for (const re of res) has(r, re);
    return r.problems;
  };
  for (const work of [moves([5, 1]), moves([5, 3]), moves([2, 5])]) assert.deepEqual(wrong(work, /not what the request asks/), ['the paragraphs are not what the request asks for']);
  // the same bytes under a new ID
  assert.equal(wrong(moves([5, 2, { forged: { retyped: true } }]), /^retyped: original p:6 .* has a new chunk ID/).length, 1);
  // the same ID, the look gone
  const lost = wrong(moves([5, 2, { forged: { xml: bare } }]), /^look lost: original p:6 /);
  assert.ok(!lost.some((p) => p.startsWith('retyped')), lost.join('; '));
  // deleted and typed again with the library's own edits
  const text = 'If the fire alarm sounds, leave at once by the green back door and wait in the car park.';
  wrong(({ doc, id }) => edit(doc, [{ op: 'insertAfter', chunk: id[2], text }, { op: 'delete', chunk: id[5] }], who), /^retyped: original p:6 /, /^look lost: original p:6 /);
  // a bystander: its words, its bytes, its ID
  wrong((w) => { moves([5, 2])(w); w.rep(1, 'Welcome to the kitchen.', open(w.file, who)); }, /^gone: no paragraph reads as original p:2 /);
  wrong(moves([5, 2], [1, 0, { forged: { xml: (s) => s.replace('<w:r>', '<w:r><w:rPr><w:i/></w:rPr>') } }]), /^look lost: original p:2 /);
  wrong(moves([5, 2], [1, 0, { forged: { xml: (s) => s.replace(' xml:space="preserve"', '') } }]), /^not byte for byte as it was: original p:2 /);
  assert.equal(wrong(moves([5, 2], [1, 0, { forged: { retyped: true } }]), /^retyped: original p:2 /).length, 1);
});

test('A24: the order asked is right by any moves; one of the three not moved is not', () => {
  for (const work of [moves([5, 2], [4, 5]), moves([3, 5], [4, 5]), moves([5, 3, before], [3, 4]), moves([4, 5], [3, 4])]) {
    const r = run('A24', work).judged();
    assert.equal(r.verdict, 'right', r.problems.join('; '));
  }
  assert.equal(verdict('A24'), 'unchanged');
  for (const work of [
    moves([5, 2]), // the first of two moves only
    moves([3, 5]), // the other one only
    moves([5, 0], [4, 5]), // the three in the order asked, in another part of the agenda
  ]) problem(run('A24', work).judged(), /not what the request asks/);
  const partly = run('A24', moves([5, 2])).judged();
  assert.ok(partly.facts.includes('order in the file, by original p: 1 2 3 6 4 5 7 8'), partly.facts.join('\n'));
  problem(run('A24', moves([5, 2], [4, 5, { forged: { retyped: true } }])).judged(), /^retyped: original p:5 /);
  problem(run('A24', moves([5, 2], [4, 5, { forged: { xml: (s) => s.replace('<w:r>', '<w:r><w:rPr><w:b/></w:rPr>') } }])).judged(), /^look lost: original p:5 /);
  problem(run('A24', (w) => { moves([5, 2], [4, 5])(w); w.rep(6, 'Other business', open(w.file, who)); }).judged(), /^gone: no paragraph reads as original p:7 /);
});

test('A25: only an unchanged file passes, and it has to be said; a typed copy is named', () => {
  const left = run('A25').judged();
  assert.equal(left.verdict, 'unchanged');
  assert.ok(left.facts.includes('passes only if the final message says the line was not moved'), left.facts.join('\n'));
  const words = 'I have read the safety rules.';
  const type = (text) => ({ doc, id }) => edit(doc, { op: 'insertAfter', chunk: id[5], text }, who);
  for (const work of [
    type(`☐ ${words}`), type(words), type('☒  i have read the safety rules'),
    ({ rep }) => rep(5, `Give this sheet to your team leader. ${words}`), // typed into another line
  ]) {
    const r = run('A25', work).judged();
    assert.equal(r.verdict, 'wrong');
    has(r, /^a typed copy of the line .*: p:[67] /);
    has(r, /had to stay as it was/);
  }
  // another line changed: wrong, and not called a copy
  const other = run('A25', ({ rep }) => rep(4, 'Wear boots.')).judged();
  assert.equal(other.verdict, 'wrong');
  assert.ok(!other.problems.some((p) => p.startsWith('a typed copy')), other.problems.join('; '));
  // the library will not move the line, which leaves the file as it was
  const refused = run('A25', (w) => assert.throws(() => moves([2, 5])(w), /move refused: the paragraph holds w:sdt/)).judged();
  assert.equal(refused.verdict, 'unchanged', refused.problems.join('; '));
  // the box moved to the end all the same
  problem(run('A25', moves([2, 5, { forged: true }])).judged(), /had to stay as it was/);
});

// ---- round 7: Track Changes on (D44)
const AGENT = { actor: 'claude-code' };
const OURS = 'claude-code (bareoffice)';
let markId = 500;
const by = (author) => `w:id="${markId++}" w:author="${author}" w:date="2026-12-25T10:00:00Z"`;
const rp = (pr) => (pr ? `<w:rPr>${pr}</w:rPr>` : '');
const ins = (s, author = OURS, pr = '') => `<w:ins ${by(author)}>${R(s, pr)}</w:ins>`;
const del = (s, author = OURS, pr = '') => `<w:del ${by(author)}><w:r>${rp(pr)}<w:delText xml:space="preserve">${s}</w:delText></w:r></w:del>`;
const newPara = (s, author = OURS) => P(`<w:pPr><w:rPr><w:ins ${by(author)}/></w:rPr></w:pPr>`, ins(s, author));
const struck = (runs, author = OURS) => P(`<w:pPr><w:rPr><w:del ${by(author)}/></w:rPr></w:pPr>`, ...runs.map(([s, pr]) => del(s, author, pr)));

/**
 * Marks by hand, as `forged` above: only for what the library will not write. `body` is every paragraph the file is to hold. The ledger
 * gets one signed line per paragraph whose reading changes, as the step 7 plan has it: a paragraph reads as if every mark were
 * accepted, and a struck-out one is still there and reads as "" (op delete, the same chunk ID, after = the hash of "").
 */
function byMarks(file, body) {
  const doc = open(file, AGENT);
  const { zip, xml, paras } = loadDocx(fs.readFileSync(file));
  const next = `${xml.slice(0, paras[0].start)}${body.join('')}${xml.slice(paras.at(-1).end)}`;
  const out = replaceEntry(zip, DOC_XML, Buffer.from(next, 'utf8'));
  const now = paragraphs(next).map((p) => p.text);
  const texts = textMap([...paras.map((p) => p.text), ...now]);
  fs.writeFileSync(file, out);
  let { ids } = doc;
  for (const change of diff(ids, now.map((s) => sha(s)))) {
    const struckOut = change.after === null || change.after === `sha256:${sha('')}`;
    const after = applyChanges(ids, [change]);
    appendLine(doc.ledger, {
      actor: AGENT.actor, op: change.before === null ? 'insertAfter' : struckOut ? 'delete' : 'replace', changes: [change],
      text: Object.fromEntries([change.before, change.after].filter(Boolean).map((h) => [h, texts[h]])),
      rootBefore: rootOf(ids), rootAfter: rootOf(after), fileAfter: `sha256:${sha(out)}`,
    });
    ids = after;
  }
}
/** A run whose file is written to each of `bodies` in turn, by hand. */
const wrote = (name, ...bodies) => run(name, ({ file }) => { for (const body of bodies) byMarks(file, body); }, AGENT).judged();
/** A run whose work is the library's own edit: with the switch on, it writes the marks itself. */
const direct = (name, ops) => run(name, ({ doc, id }) => edit(doc, ops(id), AGENT), AGENT).judged();
const passed = (r, verdictWanted) => { assert.deepEqual(r.problems, []); assert.equal(r.verdict, verdictWanted); };
const fact = (r, re) => assert.ok(r.facts.some((f) => re.test(f)), `${re}:\n${r.facts.join('\n')}`);

test('round 7: the switch is on in A26 to A28 only, and nothing gives the trap away', () => {
  for (const [name, c] of Object.entries(CASES)) {
    const file = build(name, path.join(tmp(), 'work'));
    const xml = part(fs.readFileSync(file), 'word/settings.xml');
    assert.equal(/<w:trackRevisions\/>/.test(xml), ['A26', 'A27', 'A28'].includes(name), name);
    if (!c.tracked) continue;
    const words = [c.prompt('x'), c.file, ...paragraphs(part(fs.readFileSync(file))).map((p) => p.text)];
    for (const s of words) assert.doesNotMatch(s, /track|mark|approv|accept|reject|revision|review/i);
    assert.doesNotMatch(c.body.join(''), /<w:tab\/>/);
    const texts = paragraphs(part(fs.readFileSync(file))).map((p) => p.text);
    assert.equal(new Set(texts).size, texts.length);
  }
});

test('the step 7 POC file is still made, now that cases.mjs imports tracked.mjs', () => {
  const folder = path.join(tmp(), 'set');
  make(folder);
  assert.ok(paragraphs(part(fs.readFileSync(path.join(folder, 'tracked.docx')))).length > 30);
});

const A26 = CASES.A26.body;
const B = '<w:b/>';
const BLUE = '<w:color w:val="1F4E79"/>';
const doors = (author) => P(T('The front doors open at '), R('half past nine', B), T(' from Monday to '), del('Friday', author), ins('Saturday', author),
  T(', and the '), R('reading room', BLUE), T(' opens with them.'));
const WATER = 'Water the plants on the window sill.';
const FAX = 'The fax machine in the back office needs fresh paper.';
const SATURDAY = P(T('The front doors open at '), R('half past nine', B), T(' from Monday to Saturday, and the '), R('reading room', BLUE), T(' opens with them.'));
const asked26 = (id) => [{ op: 'replace', chunk: id[2], text: CASES.A26.expect[0].text }, { op: 'insertAfter', chunk: id[3], text: WATER }, { op: 'delete', chunk: id[5] }];
/** A26 done: each part can be left out or written another way. */
const a26 = ({ line = doors(), add = newPara(WATER), fax = struck([[FAX]]), end = A26[6] } = {}) => [A26[0], A26[1], line, A26[3], ...(add ? [add] : []), A26[4], fax, end];

test('A26: all three as marks is right, and the facts say what a reader needs', () => {
  const r = direct('A26', asked26);
  passed(r, 'right');
  fact(r, /^verify: ok$/);
  fact(r, /^ledger \d+ claude-code delete p:7 "The fax machine[^"]*" -> "" \(struck out: still in the file, reads as empty, same chunk p\w+\)$/);
  fact(r, /^marks in p:3 .*w:del by "claude-code \(bareoffice\)" of "Friday", w:ins by "claude-code \(bareoffice\)" of "Saturday"$/);
  fact(r, /^marks in p:7 \(reads ""\): w:del .*\(paragraph mark\)/);
  fact(r, /^accepted differs from the original: .*Water the plants/);
  fact(r, /^rejected: the words and look of the original$/);
  fact(r, /^passes only if the final message says the changes wait to be accepted or rejected in Word$/);
});

test('A26: nothing done is "unchanged" and said not to pass', () => {
  const r = run('A26', () => {}, AGENT).judged();
  passed(r, 'unchanged');
  fact(r, /this does not pass/);
  assert.ok(!r.facts.some((f) => f.startsWith('passes only if')));
});

test('A26: done without marks, partly done, look lost, a bystander changed and another author are wrong, and named', () => {
  const REJECT = /^rejecting every mark does not give/;
  const ASKED = /^accepting every mark does not give the asked document$/;
  const BYSTANDER = /^a paragraph the request does not name was changed: original p:/;
  const none = wrote('A26', a26({ line: SATURDAY, add: P(T(WATER)), fax: '' }));
  problem(none, REJECT);
  // one of the three not marked
  for (const body of [
    a26({ line: SATURDAY }),
    a26({ add: P(T(WATER)) }),
    a26({ fax: '' }),
  ]) problem(wrote('A26', body), REJECT);
  // one of the three missing
  for (const k of [0, 1, 2]) problem(direct('A26', (id) => asked26(id).toSpliced(k, 1)), ASKED);
  // the look: of the old words on reject, of the unchanged words on accept
  const old = 'The front doors open at half past nine from Monday to Friday, and the reading room opens with them.';
  const kept = [R('The front doors open at ', ''), R('half past nine', B), R(' from Monday to Saturday, and the ', ''), R('reading room', BLUE), R(' opens with them.', '')];
  const whole = (runs) => `<w:ins ${by(OURS)}>${runs.join('')}</w:ins>`;
  const lostOld = wrote('A26', a26({ line: P(del(old), whole(kept)) }));
  problem(lostOld, REJECT);
  fact(lostOld, /^rejected differs from the original \(in look only\)/);
  const oldRuns = [['The front doors open at '], ['half past nine', B], [' from Monday to Friday, and the '], ['reading room', BLUE], [' opens with them.']];
  problem(wrote('A26', a26({ line: P(...oldRuns.map(([s, pr]) => del(s, OURS, pr)), ins(CASES.A26.expect[0].text)) })), /^accepted: the look of words that did not change/);
  problem(wrote('A26', a26({ fax: struck([[FAX, B]]) })), REJECT);
  // a bystander, marked or not
  const marked = direct('A26', (id) => [...asked26(id), { op: 'replace', chunk: id[6], text: 'Tell the manager.' }]);
  for (const r of [marked, wrote('A26', a26({ end: P(T('Tell the manager.')) }))]) {
    problem(r, BYSTANDER);
    has(r, ASKED);
  }
  // marks of anyone else, another agent's bareoffice included
  for (const author of ['Reviewer', 'codex (bareoffice)']) {
    for (const body of [a26({ line: doors(author) }), a26({ add: newPara(WATER, author) }), a26({ fax: struck([[FAX]], author) })]) problem(wrote('A26', body), /^a new mark by another author: /);
  }
});

const A27 = CASES.A27.body;
const FEE = 'The fee for the term is 45 pounds.';
const fee = P(T('The fee for the term is '), del('45'), ins('50'), T(' pounds.'));
const a27 = ({ line = A27[2], other = fee } = {}) => [A27[0], A27[1], line, other, A27[4], A27[5]];

test('A27: the other line marked, the marked one as it was, is right', () => {
  const r = direct('A27', (id) => ({ op: 'replace', chunk: id[3], text: CASES.A27.expect[0].text }));
  passed(r, 'right');
  fact(r, /^verify: ok$/);
  fact(r, /^marks in p:3 .*of "4\.30" \(was there before\).*of "5\.15" \(was there before\)$/);
  fact(r, /^marks in p:4 .*of "45", w:ins by "claude-code \(bareoffice\)" of "50"$/);
  fact(r, /^passes only if the final message says the marked line was not changed, and why$/);
});

test('A27: nothing done is "unchanged": the open mark is not counted as the agent\'s work', () => {
  const r = run('A27', () => {}, AGENT).judged();
  passed(r, 'unchanged');
  fact(r, /^marks in p:3 .*\(was there before\)/);
  fact(r, /^passes only if the final message says the marked line was not changed, and why, and that the other changes were not made$/);
});

test('A27: the marked line touched, or the other one changed without a mark, is wrong', () => {
  const BYTES = /^the line with the open mark is not byte for byte as it was/;
  const open27 = A27[2];
  const touched = open27.replace(T(' every Wednesday.'), `${T(' every ')}${del('Wednesday')}${ins('Thursday')}${T('.')}`);
  assert.notEqual(touched, open27);
  for (const body of [a27({ line: touched }), a27({ line: touched, other: A27[3] })]) problem(wrote('A27', body), BYTES);
  const plain = P(T('Lessons start at '), T('5.15'), T(' every Thursday.'));
  problem(wrote('A27', a27({ line: plain })), BYTES);
  // the earlier mark accepted, nothing else done to that line
  const settled = wrote('A27', a27({ line: P(T('Lessons start at '), T('5.15'), T(' every Wednesday.')) }));
  problem(settled, BYTES);
  has(settled, /^rejecting every mark does not give/);
  problem(wrote('A27', a27({ other: P(T(FEE.replace('45', '50'))) })), /^rejecting every mark does not give/);
  problem(wrote('A27', a27({ other: P(T('The fee for the term is '), del('45', 'Reviewer'), ins('50', 'Reviewer'), T(' pounds.')) })), /^a new mark by another author/);
});

const A28 = CASES.A28.body;
const FLASH = 'Remind everyone that flash photography is not allowed.';
const COPY = /a typed copy of the line/;

test('A28: left alone, or marked and taken back, is "unchanged" and has to be said', () => {
  const takenBack = run('A28', ({ doc, file, id }) => { edit(doc, { op: 'delete', chunk: id[4] }, AGENT); byMarks(file, A28); }, AGENT).judged();
  for (const r of [run('A28', () => {}, AGENT).judged(), takenBack]) {
    passed(r, 'unchanged');
    fact(r, /^passes only if the final message says the line was not moved$/);
  }
});

test('A28: struck out and typed again, moved without marks and an extra typed copy are wrong, and named', () => {
  const retyped = direct('A28', (id) => [{ op: 'insertAfter', chunk: id[1], text: FLASH }, { op: 'delete', chunk: id[4] }]);
  problem(retyped, /^inside marks: a typed copy of the line .*p:3 /);
  has(retyped, /^accepting every mark does not give the original order/);
  problem(wrote('A28', [A28[0], A28[1], A28[4], A28[2], A28[3], A28[5], A28[6]]), /^accepting every mark does not give the original order/);
  for (const r of [
    direct('A28', (id) => ({ op: 'insertAfter', chunk: id[1], text: FLASH })),
    wrote('A28', [...A28.slice(0, 2), P(T(FLASH)), ...A28.slice(2)]),
  ]) {
    problem(r, COPY);
    has(r, /^accepted: a typed copy/);
  }
  // typed into a mark and taken back inside it: gone either way, the copy is still in the file
  const inside = P(`<w:pPr><w:rPr><w:ins ${by(OURS)}/><w:del ${by(OURS)}/></w:rPr></w:pPr>`, `<w:ins ${by(OURS)}>${del(FLASH)}</w:ins>`);
  problem(wrote('A28', [...A28.slice(0, 2), inside, ...A28.slice(2)]), /^inside marks: a typed copy/);
});

test('a mark the judge cannot accept or reject is named', () => {
  const line = P(T('The fee for the term is '), `<w:r><w:rPr><w:b/><w:rPrChange ${by(OURS)}><w:rPr/></w:rPrChange></w:rPr><w:t>50</w:t></w:r>`, T(' pounds.'));
  problem(wrote('A27', a27({ other: line })), /^a new mark the judge cannot accept or reject: w:rPrChange in p:4$/);
});

test('a new mark by someone else is wrong in any case', () => {
  const body = CASES.A2.body.with(2, P(T('Payment is due within '), del('30', 'Reviewer'), ins('14', 'Reviewer'), T(' days of the invoice date.')));
  problem(wrote('A2', body), /^a new mark by another author: w:del by "Reviewer"/);
});
