// Q9: intent-first write order (signed log line, then the file, then ids.json). Each crash point is made real
// by taking away write permission at exactly that step, and each must be self-healing on the next open
// or flagged by verify, never a jammed document. Skipped as root (root ignores file modes).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import * as bo from '../src/index.js';
import { A, sha, sandbox, docXml, docDirOf, logPath, logLines, fixture, refused, skipRoot } from './helpers.js';
import { paragraphs } from '../src/docx.js';

const TEXT = 'text written by the crashed edit';
const hasText = (file, t) => paragraphs(docXml(file)).some((p) => p.text === t);
const idsOf = (file) => JSON.parse(fs.readFileSync(path.join(docDirOf(file), 'ids.json'), 'utf8'));
/** Run `fn` with `target` made read-only (mode `ro`), always restoring it. */
const locked = (target, ro, rw, fn) => { fs.chmodSync(target, ro); try { return fn(); } finally { fs.chmodSync(target, rw); } };

test('crash 1: the log append fails (before anything else is written): nothing changed, the handle still works', skipRoot, () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const fileBefore = fs.readFileSync(file); const logBefore = fs.readFileSync(logPath(file)); const idsBefore = idsOf(file);
  locked(logPath(file), 0o444, 0o644, () => assert.throws(() => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A), /EACCES/));
  assert.deepEqual(fs.readFileSync(file), fileBefore);
  assert.deepEqual(fs.readFileSync(logPath(file)), logBefore);
  assert.deepEqual(idsOf(file), idsBefore);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A); // same handle, now it works
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('crash 2: the log line is written but the file cannot be replaced: flagged by verify, healed by the next open', skipRoot, () => {
  const { dir, file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const idsBefore = idsOf(file); const fileBefore = fs.readFileSync(file);
  const target = doc.ids[3].id;
  locked(dir, 0o555, 0o755, () => assert.throws(() => bo.edit(doc, { op: 'replace', chunk: target, text: TEXT }, A), /edit is logged but the file could not be written/));
  assert.deepEqual(fs.readFileSync(file), fileBefore, 'the file is untouched');
  assert.deepEqual(idsOf(file), idsBefore, 'ids.json is untouched');
  assert.deepEqual(fs.readdirSync(dir).filter((f) => f.endsWith('.tmp')), [], 'no temp file left behind');
  assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'replace'], 'the intent is in the log');
  // verify flags it, in words that say what happened
  const v = bo.verify(file);
  assert.equal(v.ok, false);
  assert.ok(v.problems.some((p) => /file on disk differs/.test(p)), v.problems.join('|'));
  assert.ok(v.problems.some((p) => /ids\.json is one log line behind/.test(p)), v.problems.join('|'));
  // the stale handle is refused: the log moved on without it
  refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[4].id, text: 'x' }, A), /log moved on/);
  // not jammed: open heals. The edit never reached the file, so the file now differs from the logged state: one `outside` line.
  const again = bo.open(file, A);
  const ops = logLines(file).map((l) => l.op);
  assert.deepEqual(ops, ['open', 'replace', 'outside', 'open']);
  const out = logLines(file)[2];
  assert.equal(out.actor, 'unknown');
  assert.equal(out.changes.length, 1);
  assert.equal(out.changes[0].chunk, target);
  assert.equal(out.changes[0].after, logLines(file)[1].changes[0].before, 'the outside line puts the old text back');
  assert.deepEqual(again.ids.map((x) => x.id), doc.ids.map((x) => x.id), 'IDs unchanged');
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  bo.edit(again, { op: 'replace', chunk: target, text: TEXT }, A); // and the doc is usable
  assert.ok(hasText(file, TEXT));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('crash 3: file replaced, ids.json cannot be written: verify names the lag, open heals it with no outside line', skipRoot, () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const dir = docDirOf(file);
  const idsBefore = idsOf(file);
  locked(dir, 0o555, 0o755, () => assert.throws(() => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A), /ids\.json could not be written/));
  assert.ok(hasText(file, TEXT), 'the edit landed in the file');
  assert.deepEqual(idsOf(file), idsBefore, 'ids.json is one line behind');
  const v = bo.verify(file);
  assert.equal(v.ok, false);
  assert.deepEqual(v.problems.filter((p) => !/paragraphs|recomputed/.test(p)), ['ids.json is one log line behind (interrupted write): open the file again to heal it']);
  const again = bo.open(file, A);
  assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'replace', 'open'], 'nothing was lost, so nothing is logged as outside');
  assert.equal(again.ids[3].h, sha(TEXT));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('crash 3b: the handle stays usable after an ids.json failure, and the next edit heals ids.json', skipRoot, () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  locked(docDirOf(file), 0o555, 0o755, () => assert.throws(() => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A), /ids\.json could not be written/));
  bo.edit(doc, { op: 'replace', chunk: doc.ids[4].id, text: 'second' }, A);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('crash 4: a torn log tail (half a line): verify flags it, edit refuses, open cuts it off and keeps it in torn.log', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const good0 = fs.readFileSync(logPath(file));
  const frag = '{"seq":2,"prev":"sha256:ab';
  fs.appendFileSync(logPath(file), frag);
  assert.ok(bo.verify(file).problems.some((p) => /torn line/.test(p)));
  refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A), /torn line/);
  bo.open(file, A);
  assert.deepEqual(fs.readFileSync(path.join(docDirOf(file), 'torn.log'), 'utf8'), `${frag}\n`);
  assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'open']);
  assert.ok(fs.readFileSync(logPath(file)).subarray(0, good0.length).equals(good0), 'the good lines are untouched');
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('crash 4b: a whole line that only lacks its newline is kept, not cut', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  bo.cite(doc, doc.ids[0].id, A);
  fs.truncateSync(logPath(file), fs.statSync(logPath(file)).size - 1); // drop the final newline
  assert.ok(bo.verify(file).problems.some((p) => /torn line/.test(p)));
  bo.open(file, A);
  assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'cite', 'open']);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('crash 5: a first open that died before its log line leaves no half-document: the next open starts clean', () => {
  const { file } = sandbox(fixture('fixture'));
  bo.open(file, A);
  fs.rmSync(logPath(file)); // what a crash between ids.json and the first log line leaves behind
  assert.equal(bo.verify(file).ok, false);
  const again = bo.open(file, A);
  assert.deepEqual(logLines(file).map((l) => l.op), ['open']);
  assert.equal(again.ids.length, paragraphs(docXml(file)).length);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('crash 6: key written but key.pub not: the next use makes key.pub from the key, never a new key', () => {
  const { file, home } = sandbox(fixture('fixture'));
  bo.open(file, A);
  const key = fs.readFileSync(path.join(home, 'key'));
  const pub = fs.readFileSync(path.join(home, 'key.pub'));
  fs.rmSync(path.join(home, 'key.pub'));
  bo.open(file, A);
  assert.deepEqual(fs.readFileSync(path.join(home, 'key')), key);
  assert.deepEqual(fs.readFileSync(path.join(home, 'key.pub')), pub);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

// ---- tamper must not look like a crash
test('tamper: a hand-edited ids.json is refused by open and named as a root mismatch (not as a lag)', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const f = path.join(docDirOf(file), 'ids.json');
  const ids = idsOf(file);
  [ids[0].id, ids[1].id] = [ids[1].id, ids[0].id];
  fs.writeFileSync(f, JSON.stringify(ids));
  refused(file, () => bo.open(file, A), /ids\.json does not match the log/);
  const v = bo.verify(file);
  assert.ok(v.problems.includes('ids.json root differs from last logged root_after'), v.problems.join('|'));
  assert.ok(!v.problems.some((p) => /behind/.test(p)));
  assert.ok(doc);
});

test('tamper: ids.json rolled back to an older SIGNED state is healed to the state the log says, so nothing is gained', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const f = path.join(docDirOf(file), 'ids.json');
  const old = fs.readFileSync(f);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A);
  const truth = idsOf(file);
  fs.writeFileSync(f, old); // the rollback
  assert.ok(bo.verify(file).problems.some((p) => /behind/.test(p)));
  const again = bo.open(file, A);
  assert.deepEqual(again.ids, truth);
  assert.deepEqual(idsOf(file), truth);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('tamper: ids.json two lines behind is not a crash (at most one line can lag): refused', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const f = path.join(docDirOf(file), 'ids.json');
  const old = fs.readFileSync(f);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'one' }, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[4].id, text: 'two' }, A);
  fs.writeFileSync(f, old);
  refused(file, () => bo.open(file, A), /ids\.json does not match the log/);
  assert.ok(bo.verify(file).problems.includes('ids.json root differs from last logged root_after'));
});
