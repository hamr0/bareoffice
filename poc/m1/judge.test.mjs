// Shows the judge can fail. node --test poc/m1/judge.test.mjs
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { open, edit, cite } from '../../src/index.js';
import { tmp, T, docXml } from '../../test/helpers.js';
import { build, docx, CASES, MIXED, P, row } from './cases.mjs';
import { judge } from './judge.mjs';
import { afterWrite } from './person.mjs';

const who = { actor: 'agent:t' };
/** A run folder with the work done by the library directly, as `work` says. */
function run(name, work = () => {}) {
  const dir = tmp();
  const store = path.join(dir, 'store');
  process.env.BAREOFFICE_HOME = store;
  process.env.M1_PERSON_MARK = path.join(dir, 'person.mark');
  const file = build(name, path.join(dir, 'work'));
  fs.copyFileSync(file, path.join(dir, 'before.docx'));
  fs.writeFileSync(path.join(dir, 'meta.json'), JSON.stringify({ case: name, model: 'none', run: 0, file, store, actor: who.actor }));
  const doc = open(file, who);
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
