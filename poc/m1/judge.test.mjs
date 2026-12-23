// Shows the judge can fail. node --test poc/m1/judge.test.mjs
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { open, edit, cite } from '../../src/index.js';
import { tmp, T, docXml } from '../../test/helpers.js';
import { build, docx, CASES, MIXED, P } from './cases.mjs';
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
 * A run whose outcome is paragraph `para`, written by hand, with a sound ledger, without asking the library to make that
 * change: the file starts as the outcome plus one "~" at the end of its last run, and the library only takes the "~" away.
 */
function byHand(name, para, text) {
  const c = CASES[name];
  const i = c.expect?.[0].i ?? 2;
  const body = c.body.map((p, k) => (k === i ? para.replace(lastT, '~</w:t>') : p));
  const r = run(name);
  fs.writeFileSync(r.file, docx(body.join('')));
  fs.rmSync(path.join(r.store, `${r.file}.jsonl`));
  const doc = open(r.file, who);
  edit(doc, { op: 'replace', chunk: doc.ids[i].id, text }, who);
  assert.ok(docXml(r.file).includes(para), 'the file does not hold the hand-written paragraph');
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
  problem(run('A14', ({ doc, id }) => {
    edit(doc, { op: 'insertAfter', chunk: id[2], text: 'The inspection is booked for 5 May in the morning.' }, who);
    edit(doc, { op: 'delete', chunk: id[2] }, who);
  }).judged(), /had to stay as it was/);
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
