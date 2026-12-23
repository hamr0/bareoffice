// Shows the judge can fail. node --test poc/m1/judge.test.mjs
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { open, edit, cite } from '../../src/index.js';
import { tmp } from '../../test/helpers.js';
import { build, CASES } from './cases.mjs';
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
