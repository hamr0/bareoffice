// Q9: intent-first write order (signed ledger line, then the file). Each crash point is made real
// by taking away write permission at exactly that step, and each must be self-healing on the next open
// or flagged by verify, never a jammed document. Skipped as root (root ignores file modes).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { pathToFileURL, fileURLToPath } from 'node:url';
import * as bo from '../src/index.js';
import { A, sandbox, docXml, logPath, logLines, filesUnder, fixture, refused, skipRoot, snap, sha, miniDocx } from './helpers.js';
import { paragraphs } from '../src/docx.js';
import { writeAtomic } from '../src/store.js';

const TEXT = 'text written by the crashed edit';
const hasText = (file, t) => paragraphs(docXml(file)).some((p) => p.text === t);
/** Run `fn` with `target` made read-only (mode `ro`), always restoring it. */
const locked = (target, ro, rw, fn) => { fs.chmodSync(target, ro); try { return fn(); } finally { fs.chmodSync(target, rw); } };

test('crash 1: the log append fails (before anything else is written): nothing changed, the handle still works', skipRoot, () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const fileBefore = fs.readFileSync(file); const logBefore = fs.readFileSync(logPath(file));
  locked(logPath(file), 0o444, 0o644, () => assert.throws(() => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A), /EACCES/));
  assert.deepEqual(fs.readFileSync(file), fileBefore);
  assert.deepEqual(fs.readFileSync(logPath(file)), logBefore);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A); // same handle, now it works
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('crash 2: the log line is written but the file cannot be replaced: flagged by verify, healed by the next open', skipRoot, () => {
  const { dir, file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const fileBefore = fs.readFileSync(file);
  const target = doc.ids[3].id;
  locked(dir, 0o555, 0o755, () => assert.throws(() => bo.edit(doc, { op: 'replace', chunk: target, text: TEXT }, A), /edit is logged but the file could not be written/));
  assert.deepEqual(fs.readFileSync(file), fileBefore, 'the file is untouched');
  assert.deepEqual(fs.readdirSync(dir).sort(), ['doc.docx', 'store'], 'no temp file left behind');
  assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'replace'], 'the intent is in the log');
  // verify flags it, in words that say what happened
  const v = bo.verify(file);
  assert.equal(v.ok, false);
  assert.ok(v.problems.some((p) => /file on disk differs/.test(p)), v.problems.join('|'));
  assert.ok(v.problems.some((p) => /root recomputed from the file differs/.test(p)), v.problems.join('|'));
  // the stale handle is refused: the log moved on without it
  refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[4].id, text: 'x' }, A), /ledger moved on/);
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

test('crash 2b: a move logged but never written: flagged by verify, healed by the next open, the file as it was', skipRoot, () => {
  const { dir, file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const fileBefore = fs.readFileSync(file);
  const ids = doc.ids.map((x) => x.id);
  locked(dir, 0o555, 0o755, () => assert.throws(() => bo.edit(doc, { op: 'moveAfter', chunk: ids[3], anchor: ids[6] }, A), /edit is logged but the file could not be written/));
  assert.deepEqual(fs.readFileSync(file), fileBefore);
  assert.deepEqual(doc.ids.map((x) => x.id), ids, 'the handle kept its order');
  assert.ok(bo.verify(file).problems.some((p) => /file on disk differs/.test(p)));
  const again = bo.open(file, A);
  assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'moveAfter', 'outside', 'open']);
  assert.deepEqual(again.ids.map((x) => x.h), doc.ids.map((x) => x.h), 'the old order is back');
  // the put-back is an outside change like any other: it has no move in it, so the paragraph that had moved gets a new ID
  assert.deepEqual(again.ids.map((x) => x.id).filter((_, k) => k !== 3), ids.filter((_, k) => k !== 3));
  assert.notEqual(again.ids[3].id, ids[3]);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  bo.edit(again, { op: 'moveAfter', chunk: again.ids[3].id, anchor: ids[6] }, A);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('crash 3: a hard kill in the middle of the atomic file write leaves a temp file: the next open removes it and the doc is fine', () => {
  const { dir, file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  fs.writeFileSync(`${file}.bareoffice.tmp`, 'half a docx'); // what a kill between write and rename leaves
  assert.deepEqual(fs.readdirSync(dir).sort(), ['doc.docx', 'doc.docx.bareoffice.tmp', 'store']);
  bo.open(file, A);
  assert.deepEqual(fs.readdirSync(dir).sort(), ['doc.docx', 'store']);
  assert.ok(doc);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('crash 3b: an atomic write that fails at the rename (temp already written) removes its temp file', () => {
  const { dir } = sandbox(fixture('fixture'));
  const target = path.join(dir, 'target');
  fs.mkdirSync(path.join(target, 'inside'), { recursive: true }); // a rename onto a non-empty directory fails
  assert.throws(() => writeAtomic(target, 'data', 0o644, { end: 0, check() {} })); // on Windows this is one of the errors that is tried again
  assert.deepEqual(fs.readdirSync(dir).sort(), ['doc.docx', 'target']);
});

test('crash 4: a torn log tail (half a line): verify flags it, edit refuses, open cuts it off and no other file appears', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const good0 = fs.readFileSync(logPath(file));
  const frag = '{"signed":{"seq":2,"prev":"sha256:ab';
  fs.appendFileSync(logPath(file), frag);
  assert.ok(bo.verify(file).problems.some((p) => /torn line/.test(p)));
  refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A), /torn line/);
  bo.open(file, A);
  assert.ok(!filesUnder(process.env.BAREOFFICE_HOME).some((f) => /torn/.test(f)), 'no repair log');
  assert.equal(filesUnder(process.env.BAREOFFICE_HOME).length, 3, 'key, key.pub, the ledger');
  assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'open']);
  assert.ok(fs.readFileSync(logPath(file)).subarray(0, good0.length).equals(good0), 'the good lines are untouched');
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('crash 4b: a whole line that only lacks its newline is kept, not cut', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  bo.cite(doc, doc.ids[0].id, 'Fixture', A);
  fs.truncateSync(logPath(file), fs.statSync(logPath(file)).size - 1); // drop the final newline
  assert.ok(bo.verify(file).problems.some((p) => /torn line/.test(p)));
  bo.open(file, A);
  assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'cite', 'open']);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('crash 5: a first open torn mid-line, or a ledger lost, leaves no half-document: the next open starts clean', () => {
  const { file } = sandbox(fixture('fixture'));
  bo.open(file, A);
  const first = fs.readFileSync(logPath(file), 'utf8');
  fs.writeFileSync(logPath(file), first.slice(0, 200)); // the first line cut mid-write
  assert.ok(bo.verify(file).problems.some((p) => /torn line/.test(p)));
  let again = bo.open(file, A);
  assert.deepEqual(logLines(file).map((l) => [l.seq, l.op]), [[0, 'open']]);
  assert.equal(again.ids.length, paragraphs(docXml(file)).length);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  fs.rmSync(logPath(file)); // ledger gone entirely
  assert.equal(bo.verify(file).ok, false);
  again = bo.open(file, A);
  assert.deepEqual(logLines(file).map((l) => l.op), ['open']);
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
const rewrite = (file, f) => {
  const lines = fs.readFileSync(logPath(file), 'utf8').trim().split('\n').map((l) => JSON.parse(l));
  f(lines);
  fs.writeFileSync(logPath(file), `${lines.map((l) => JSON.stringify(l)).join('\n')}\n`);
};

test('tamper: a hand-edited change in the ledger is refused by open and named by verify (bad signature, not a crash)', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A);
  rewrite(file, (l) => { l[1].signed.changes[0].chunk = doc.ids[4].id; });
  refused(file, () => bo.open(file, A), /ledger does not replay/);
  const v = bo.verify(file);
  assert.ok(v.problems.includes('line 2: bad signature'), v.problems.join('|'));
});

test('tamper: the newest line cut off (a rollback) is not a crash: verify flags the file, open logs it as outside', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A);
  rewrite(file, (l) => l.pop());
  assert.ok(bo.verify(file).problems.some((p) => /file on disk differs/.test(p)));
  bo.open(file, A);
  assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'outside', 'open'], 'the edit is now an outside change by unknown: traced, not hidden');
  assert.equal(logLines(file)[1].actor, 'unknown');
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('tamper: a ledger line from the middle removed is not a crash: open refuses, verify names the gap', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'one' }, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'two' }, A);
  rewrite(file, (l) => l.splice(1, 1));
  refused(file, () => bo.open(file, A), /ledger does not replay/);
  assert.ok(bo.verify(file).problems.some((p) => /seq is 2, expected 1/.test(p)));
});

// ---- the write lock (<ledger>.lock): two processes that both opened the same doc must never fork the chain
const lockOf = (file) => `${logPath(file)}.lock`;
const SRC = pathToFileURL(path.join(path.dirname(fileURLToPath(import.meta.url)), '..', 'src', 'index.js')).href;
/** Wait until `ready()`, but fail, not hang, when the child that was to make it so has ended (`done` is its result). */
async function until(ready, done) {
  let ended;
  done.then((r) => { ended = r; });
  while (!ready()) {
    assert.equal(ended, undefined, `the child ended before it was ready: ${JSON.stringify(ended)}`);
    await new Promise((r) => setTimeout(r, 2));
  }
}
/** A child process: open `file`, say ready, wait for the go file, then edit chunk `k`. Prints one JSON line {ok} or {err}. */
const CHILD = `
import fs from 'node:fs';
const bo = await import(process.argv[1]);
const [, , file, k, ready, go] = process.argv;
const doc = bo.open(file, { actor: 'agent:child' });
fs.writeFileSync(ready, '');
while (!fs.existsSync(go)) { /* spin: both children release together */ }
try { bo.edit(doc, { op: 'replace', chunk: doc.ids[Number(k)].id, text: 'child ' + k }, { actor: 'agent:child' }); console.log(JSON.stringify({ ok: true })); }
catch (e) { console.log(JSON.stringify({ err: e.message })); }
`;
/** Run two children on the same doc, released together; resolves with their results. */
async function race(dir, file) {
  const go = path.join(dir, 'go');
  const kids = [3, 4].map((k) => {
    const ready = path.join(dir, `ready${k}`);
    const c = spawn(process.execPath, ['--input-type=module', '-e', CHILD, SRC, file, String(k), ready, go], { env: process.env });
    let out = ''; let err = '';
    c.stdout.on('data', (d) => { out += d; }); c.stderr.on('data', (d) => { err += d; });
    return { ready, done: new Promise((r) => c.on('close', () => r(out.trim() ? JSON.parse(out) : { err: `child died: ${err}` }))) };
  });
  await Promise.all(kids.map((c) => until(() => fs.existsSync(c.ready), c.done)));
  fs.writeFileSync(go, '');
  return Promise.all(kids.map((c) => c.done));
}

test('lock 1: two processes edit the same doc at once: the chain never forks, the loser is refused cleanly', async () => {
  const TRIALS = Number(process.env.LOCK_TRIALS ?? 6);
  for (let t = 0; t < TRIALS; t += 1) {
    const { dir, file } = sandbox(fixture('fixture'));
    bo.open(file, A); // the ledger exists, so the children race on edit, not on the first line
    const res = await race(dir, file);
    for (const r of res) assert.ok(r.ok || /ledger moved on|file changed since open|ledger is busy/.test(r.err), `trial ${t}: ${JSON.stringify(r)}`);
    const seqs = logLines(file).map((l) => l.seq);
    assert.deepEqual(seqs, seqs.map((_, i) => i), `trial ${t}: seqs must be 0..n, got ${seqs}`);
    assert.equal(logLines(file).filter((l) => l.op === 'replace').length, res.filter((r) => r.ok).length, `trial ${t}: one replace line per success`);
    assert.ok(res.some((r) => r.ok), `trial ${t}: somebody must win`);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] }, `trial ${t}`);
    assert.equal(fs.existsSync(lockOf(file)), false, 'the lock is gone after the call');
  }
});

test('lock 2: a lock left by a dead process is taken over, and removed afterwards', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const dead = spawn(process.execPath, ['-e', '0']); // a pid that has certainly exited by the time we look
  return new Promise((resolve) => dead.on('close', () => {
    fs.writeFileSync(lockOf(file), String(dead.pid));
    bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A);
    assert.ok(hasText(file, TEXT));
    assert.equal(fs.existsSync(lockOf(file)), false);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
    resolve();
  }));
});

test('lock 3: a lock held by a live process makes open, edit and cite wait, then refuse with "ledger is busy" and write nothing', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  fs.writeFileSync(lockOf(file), String(process.ppid)); // a live process that is not us (our own pid counts as stale)
  try {
    const t0 = Date.now();
    refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A), /ledger is busy/);
    assert.ok(Date.now() - t0 >= 1500, 'it waited before giving up');
    refused(file, () => bo.cite(doc, doc.ids[3].id, paragraphs(docXml(file))[3].text.slice(0, 4), A), /ledger is busy/);
    refused(file, () => bo.open(file, A), /ledger is busy/);
  } finally { fs.rmSync(lockOf(file), { force: true }); }
  assert.equal(logLines(file).length, 1, 'only the first open is in the ledger');
});

test('lock 4: a lock with no readable pid is stale only once it is old', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  fs.writeFileSync(lockOf(file), '');
  try { refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A), /ledger is busy/); } finally { /* keep the lock for the next step */ }
  const old = new Date(Date.now() - 60000);
  fs.utimesSync(lockOf(file), old, old);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A);
  assert.ok(hasText(file, TEXT));
  assert.equal(fs.existsSync(lockOf(file)), false);
});

// ---- readers and openers against a write in flight: the ledger and the document are one pair, seen only under the lock
/** A child that opens `file`, then edits chunk 3 with its rename held up for `ms` (a stand-in for a slow disk): the ledger is ahead of the file, the temp file exists. */
const SLOW = `
import fs from 'node:fs';
const bo = await import(process.argv[1]);
const [, , file, ready, ms] = process.argv;
const doc = bo.open(file, { actor: 'agent:child' });
const rename = fs.renameSync;
fs.renameSync = (a, b) => { fs.writeFileSync(ready, ''); Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, Number(ms)); return rename(a, b); };
try { bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'slow child' }, { actor: 'agent:child' }); console.log(JSON.stringify({ ok: true })); }
catch (e) { console.log(JSON.stringify({ err: e.message })); }
`;
/** Start the slow writer; resolves once it sits between its ledger line and its file replace. */
async function slowWriter(dir, file, ms = 800) {
  const ready = path.join(dir, 'slow-ready');
  const c = spawn(process.execPath, ['--input-type=module', '-e', SLOW, SRC, file, ready, String(ms)], { env: process.env });
  let out = ''; let err = '';
  c.stdout.on('data', (d) => { out += d; }); c.stderr.on('data', (d) => { err += d; });
  const done = new Promise((r) => c.on('close', () => r(out.trim() ? JSON.parse(out) : { err: `child died: ${err}` })));
  await until(() => fs.existsSync(ready), done);
  return { done };
}
const TRIALS = Number(process.env.LOCK_TRIALS ?? 6);

test('lock 5: open() during another process\'s write waits: it keeps that writer\'s temp file and logs no false `outside` line', async () => {
  for (let t = 0; t < TRIALS; t += 1) {
    const { dir, file } = sandbox(fixture('fixture'));
    bo.open(file, A);
    const { done } = await slowWriter(dir, file);
    bo.open(file, A); // blocks until the child's lock is gone
    assert.deepEqual(await done, { ok: true }, `trial ${t}: the writer's rename must still succeed`);
    assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'open', 'replace', 'open'], `trial ${t}: no outside line`);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] }, `trial ${t}`);
    assert.equal(fs.existsSync(lockOf(file)), false);
  }
});

test('lock 6: verify() during another process\'s write waits for it: no false "changed outside bareoffice"', async () => {
  for (let t = 0; t < TRIALS; t += 1) {
    const { dir, file } = sandbox(fixture('fixture'));
    bo.open(file, A);
    const { done } = await slowWriter(dir, file);
    const v = bo.verify(file);
    assert.deepEqual(v, { ok: true, problems: [] }, `trial ${t}`);
    assert.deepEqual(await done, { ok: true });
    assert.equal(fs.existsSync(lockOf(file)), false, 'verify leaves no lock behind');
  }
});

test('lock 7: a lock whose owner is alive is never taken over, however old; verify and open refuse "busy"', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  fs.writeFileSync(lockOf(file), String(process.ppid));
  const old = new Date(Date.now() - 120000);
  fs.utimesSync(lockOf(file), old, old);
  try {
    refused(file, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A), /ledger is busy/);
    refused(file, () => bo.open(file, A), /ledger is busy/);
    refused(file, () => bo.verify(file), /ledger is busy.*\.lock/);
    assert.equal(fs.readFileSync(lockOf(file), 'utf8'), String(process.ppid), 'the live owner\'s lock is untouched');
  } finally { fs.rmSync(lockOf(file), { force: true }); }
});

test('lock 9: a lock holding our own pid is stale (withLock is not reentrant): it is taken over', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  fs.writeFileSync(lockOf(file), String(process.pid));
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A);
  assert.ok(hasText(file, TEXT));
  assert.equal(fs.existsSync(lockOf(file)), false);
});

test('lock 10: verify is a pure reader: on a read-only store it returns ok and creates nothing', skipRoot, () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A);
  const store = process.env.BAREOFFICE_HOME;
  const before = snap(file);
  const modes = (d) => fs.readdirSync(d, { withFileTypes: true }).flatMap((e) => [path.join(d, e.name), ...(e.isDirectory() ? modes(path.join(d, e.name)) : [])]);
  const all = [store, ...modes(store)];
  const orig = new Map(all.map((f) => [f, fs.statSync(f).mode]));
  all.forEach((f) => fs.chmodSync(f, fs.statSync(f).isDirectory() ? 0o500 : 0o400));
  try {
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  } finally { [...all].reverse().forEach((f) => fs.chmodSync(f, orig.get(f))); }
  assert.deepEqual(snap(file), before, 'nothing created, changed or removed');
});

test('lock 11: verify with a live lock that never releases waits about 2 s, then refuses "busy", naming the lock; the store is untouched', () => {
  const { file } = sandbox(fixture('fixture'));
  bo.open(file, A);
  fs.writeFileSync(lockOf(file), String(process.ppid));
  try {
    const before = snap(file);
    const t0 = Date.now();
    assert.throws(() => bo.verify(file), (e) => /ledger is busy/.test(e.message) && e.message.includes(lockOf(file)));
    const ms = Date.now() - t0;
    assert.ok(ms >= 1500 && ms < 4000, `waited ${ms} ms`);
    assert.deepEqual(snap(file), before);
  } finally { fs.rmSync(lockOf(file), { force: true }); }
});

test('lock 12: a write that starts and finishes while verify is reading is noticed, and the read is repeated: no false "changed outside"', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const read = fs.readFileSync;
  let fired = false;
  fs.readFileSync = (f, ...r) => { // the docx read: a whole edit lands right after it, before the ledger is read
    const out = read(f, ...r);
    if (!fired && f === file) { fired = true; fs.readFileSync = read; bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A); }
    return out;
  };
  try { assert.deepEqual(bo.verify(file), { ok: true, problems: [] }); } finally { fs.readFileSync = read; }
  assert.ok(fired && hasText(file, TEXT));
});

/** Two children open a document that has no ledger yet, released together. */
const FIRST = `
import fs from 'node:fs';
const bo = await import(process.argv[1]);
const [, , file, ready, go] = process.argv;
fs.writeFileSync(ready, '');
while (!fs.existsSync(go)) { /* spin */ }
try { bo.open(file, { actor: 'agent:child' }); console.log(JSON.stringify({ ok: true })); } catch (e) { console.log(JSON.stringify({ err: e.message })); }
`;

test('lock 8: two processes open a brand-new document at once: exactly one first line, the chain verifies', async () => {
  for (let t = 0; t < TRIALS; t += 1) {
    const { dir, file } = sandbox(fixture('fixture'));
    const go = path.join(dir, 'go');
    const kids = [1, 2].map((k) => {
      const ready = path.join(dir, `ready${k}`);
      const c = spawn(process.execPath, ['--input-type=module', '-e', FIRST, SRC, file, ready, go], { env: process.env });
      let out = ''; let err = '';
      c.stdout.on('data', (d) => { out += d; }); c.stderr.on('data', (d) => { err += d; });
      return { ready, done: new Promise((r) => c.on('close', () => r(out.trim() ? JSON.parse(out) : { err: `child died: ${err}` }))) };
    });
      await Promise.all(kids.map((c) => until(() => fs.existsSync(c.ready), c.done)));
    fs.writeFileSync(go, '');
    assert.deepEqual(await Promise.all(kids.map((c) => c.done)), [{ ok: true }, { ok: true }], `trial ${t}`);
    assert.deepEqual(logLines(file).map((l) => [l.seq, l.op]), [[0, 'open'], [1, 'open']], `trial ${t}: one seq 0, then the second open`);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] }, `trial ${t}`);
  }
});

// ---- a list of edits stopped in the middle: the first k are written, the ledger is at most one line ahead
const five = (doc) => [3, 4, 5, 6, 7].map((k) => ({ op: 'replace', chunk: doc.ids[k].id, text: `list edit ${k}` }));
const written = (file) => [3, 4, 5, 6, 7].map((k) => hasText(file, `list edit ${k}`));
/** Run `fn` with `after(n)` called round the n-th atomic write (1-based): `after` gets the real rename to call, or not. */
function onRename(at, fn) {
  const rename = fs.renameSync;
  let n = 0;
  fs.renameSync = (a, b) => at((n += 1), () => rename(a, b));
  try { return fn(); } finally { fs.renameSync = rename; }
}

test('list 1: another program changes the file between two writes: its change survives, the error says how many were written', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const theirs = miniDocx('<w:p><w:r><w:t>written by another program</w:t></w:r></w:p>');
  onRename((n, go) => { go(); if (n === 2) fs.writeFileSync(file, theirs); }, () => {
    assert.throws(() => bo.edit(doc, five(doc), A), /^Error: 2 of 5 edits were written, the rest were not: file changed since open: open it again$/);
  });
  assert.deepEqual(fs.readFileSync(file), theirs, 'their change is not overwritten');
  assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'replace', 'replace'], 'no line for an edit that was not written');
  assert.equal(`sha256:${doc.fileHash}`, logLines(file).at(-1).file_after, 'the handle holds what was written');
  bo.open(file, A);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('list 2: a change made while the edits are being checked is seen before the first line: nothing is written', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const log = fs.readFileSync(logPath(file));
  const theirs = miniDocx('<w:p><w:r><w:t>written by another program</w:t></w:r></w:p>');
  const read = fs.readFileSync;
  let fired = false;
  fs.readFileSync = (f, ...r) => { const out = read(f, ...r); if (!fired && f === file) { fired = true; fs.writeFileSync(file, theirs); } return out; };
  try { assert.throws(() => bo.edit(doc, five(doc), A), /^Error: file changed since open: open it again$/); } finally { fs.readFileSync = read; }
  assert.deepEqual(fs.readFileSync(file), theirs);
  assert.deepEqual(fs.readFileSync(logPath(file)), log);
});

test('list 3: the file write fails at edit k: the error says so, the handle matches the file, open and verify are sound', () => {
  for (const k of [1, 3, 5]) {
    const { dir, file } = sandbox(fixture('fixture'));
    const doc = bo.open(file, A);
    const at = k === 1 ? '^Error: ' : `^Error: ${k - 1} of 5 edits were written, the rest were not: `;
    onRename((n, go) => { if (n === k) throw new Error('disk full'); go(); }, () => {
      assert.throws(() => bo.edit(doc, five(doc), A), new RegExp(`${at}edit is logged but the file could not be written \\(disk full\\): open the file again$`));
    });
    assert.deepEqual(written(file), [3, 4, 5, 6, 7].map((_, i) => i < k - 1), `k=${k}`);
    assert.equal(logLines(file).length, 1 + k, 'one line ahead of the file');
    assert.equal(`sha256:${doc.fileHash}`, `sha256:${sha(fs.readFileSync(file))}`);
    assert.deepEqual(bo.read(doc).map((x) => x.text), paragraphs(docXml(file)).map((p) => p.text), 'the handle still reads what is on disk');
    assert.deepEqual(fs.readdirSync(dir).sort(), ['doc.docx', 'store'], 'no temp file');
    const again = bo.open(file, A);
    assert.deepEqual(again.ids, doc.ids);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  }
});

/** A child that opens `file`, edits five chunks in one list, and dies by SIGKILL at the `k`-th file write, before or after its rename. */
const KILLED = `
import fs from 'node:fs';
const bo = await import(process.argv[1]);
const [, , file, k, when] = process.argv;
const doc = bo.open(file, { actor: 'agent:child' });
const rename = fs.renameSync;
let n = 0;
fs.renameSync = (a, b) => {
  n += 1;
  if (n < Number(k)) return rename(a, b);
  if (when === 'after') rename(a, b);
  process.kill(process.pid, 'SIGKILL');
  // the signal can take effect a little later, so this thread goes no further; bounded, so that it cannot hang
  Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 30_000);
  throw new Error('the kill did not end the process');
};
bo.edit(doc, [3, 4, 5, 6, 7].map((i) => ({ op: 'replace', chunk: doc.ids[i].id, text: 'list edit ' + i })), { actor: 'agent:child' });
`;

test('list 4: a kill in the middle of a list leaves a sound document with the first edits; open and verify are sound', async () => {
  for (const [k, when] of [[1, 'before'], [3, 'before'], [3, 'after'], [5, 'before']]) {
    const { dir, file } = sandbox(fixture('fixture'));
    const child = spawn(process.execPath, ['--input-type=module', '-e', KILLED, SRC, file, String(k), when], { env: process.env });
    let err = '';
    child.stderr.on('data', (d) => { err += d; });
    const end = await new Promise((r) => child.on('close', (code, signal) => r([code, signal])));
    // silent: on Windows a kill shows as exit code 1, as an uncaught error does, and only an error writes here
    assert.equal(err, '', `${k} ${when}`);
    assert.deepEqual(end, process.platform === 'win32' ? [1, null] : [null, 'SIGKILL'], `${k} ${when}`);
    const done = when === 'after' ? k : k - 1;
    assert.deepEqual(written(file), [3, 4, 5, 6, 7].map((_, i) => i < done), `${k} ${when}`);
    assert.equal(logLines(file).filter((l) => l.op === 'replace').length, k);
    bo.open(file, A); // takes over the dead child's lock and removes its temp file
    assert.deepEqual(logLines(file).map((l) => l.op), ['open', ...Array(k).fill('replace'), ...(when === 'before' ? ['outside'] : []), 'open']);
    assert.deepEqual(fs.readdirSync(dir).sort(), ['doc.docx', 'store']);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  }
});

// ---- the save on Windows: a file that another process has open cannot be replaced for that moment
/** Run `fn` with the platform reading `platform` and renames refused with `code`: the first `times` of them, or those for which `times(try)` is true; says how the tries went. */
function renameRefused(platform, code, times, fn) {
  const rename = fs.renameSync;
  const actual = Object.getOwnPropertyDescriptor(process, 'platform');
  const seen = { tries: 0, first: 0 };
  fs.renameSync = (a, b) => {
    seen.tries += 1;
    seen.first ||= Date.now();
    if (typeof times === 'function' ? times(seen.tries) : seen.tries <= times) throw Object.assign(new Error(`${code}: refused, rename '${a}' -> '${b}'`), { code });
    return rename(a, b);
  };
  Object.defineProperty(process, 'platform', { ...actual, value: platform });
  try { fn(); } finally { fs.renameSync = rename; Object.defineProperty(process, 'platform', actual); }
  return seen;
}
const change = (doc) => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: TEXT }, A);

test('rename 1: on Windows a save refused for a moment is tried again and lands: one line, no temp file', () => {
  for (const code of ['EPERM', 'EACCES', 'EBUSY']) {
    const { dir, file } = sandbox(fixture('fixture'));
    const doc = bo.open(file, A);
    const { tries } = renameRefused('win32', code, 3, () => change(doc));
    assert.equal(tries, 4, code);
    assert.ok(hasText(file, TEXT), code);
    assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'replace'], code);
    assert.deepEqual(fs.readdirSync(dir).sort(), ['doc.docx', 'store'], code);
    assert.equal(fs.existsSync(lockOf(file)), false, code);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] }, code);
  }
});

test('rename 2: on Windows a save refused for good fails after about 1 s with the same error; no temp file or lock; open heals', () => {
  const { dir, file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const before = fs.readFileSync(file);
  const t0 = Date.now();
  const { tries, first } = renameRefused('win32', 'EPERM', Infinity, () => assert.throws(() => change(doc),
    /^Error: edit is logged but the file could not be written \(EPERM: refused, rename .*\): open the file again$/));
  const end = Date.now();
  // at least 1 s, counted from before the edit; under 2 s, counted from the first try, so that working the edit out is not in it
  assert.ok(tries > 1 && end - t0 >= 1000 && end - first < 2000, `${tries} tries in ${end - first} ms, ${end - t0} ms in all`);
  assert.deepEqual(fs.readFileSync(file), before);
  assert.deepEqual(fs.readdirSync(dir).sort(), ['doc.docx', 'store']);
  assert.equal(fs.existsSync(lockOf(file)), false);
  assert.equal(bo.verify(file).ok, false);
  bo.open(file, A);
  assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'replace', 'outside', 'open']);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('rename 3: the save is tried exactly once on another system, and on Windows for another error', () => {
  // another system is faked only where the real one is not Windows: there, a path cannot be resolved under it (EINVAL)
  const others = process.platform === 'win32' ? [] : [['linux', 'EPERM'], ['darwin', 'EACCES'], ['linux', 'EBUSY']];
  for (const [platform, code] of [...others, ['win32', 'ENOSPC']]) {
    const { dir, file } = sandbox(fixture('fixture'));
    const doc = bo.open(file, A);
    const { tries } = renameRefused(platform, code, Infinity, () => assert.throws(() => change(doc), new RegExp(`could not be written \\(${code}: `)));
    assert.equal(tries, 1, `${platform} ${code}`);
    assert.deepEqual(fs.readdirSync(dir).sort(), ['doc.docx', 'store']);
  }
});

/** A child that holds `file` open for reading for 300 ms from the moment `ready` exists. */
const HOLDS = `
import fs from 'node:fs';
const [, file, ready] = process.argv;
const fd = fs.openSync(file, 'r');
fs.writeFileSync(ready, '');
Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 300);
fs.closeSync(fd);
`;
// On Linux this passes without the retry too (an open file can be replaced there): its proof can only come from Windows.
test('rename 4: a save while another process has the document open for reading succeeds', async () => {
  const { dir, file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const ready = path.join(dir, 'ready');
  const child = spawn(process.execPath, ['--input-type=module', '-e', HOLDS, file, ready], { stdio: 'ignore' });
  const done = new Promise((r) => child.on('close', r));
  await until(() => fs.existsSync(ready), done);
  change(doc);
  assert.equal(await done, 0);
  assert.ok(hasText(file, TEXT));
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('rename 5: on Windows another program saves during the wait: its save stays, the edit is refused; open logs it', () => {
  const { dir, file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const theirs = miniDocx('<w:p><w:r><w:t>written by another program</w:t></w:r></w:p>');
  const during = (n) => { if (n === 2) fs.writeFileSync(file, theirs); return n <= 3; };
  const { tries } = renameRefused('win32', 'EPERM', during, () => assert.throws(() => change(doc),
    /^Error: edit is logged but the file could not be written \(file changed since open: open it again\): open the file again$/));
  assert.equal(tries, 2, 'no try after the change was seen');
  assert.deepEqual(fs.readFileSync(file), theirs, 'their save is not overwritten');
  assert.deepEqual(fs.readdirSync(dir).sort(), ['doc.docx', 'store'], 'no temp file');
  assert.equal(fs.existsSync(lockOf(file)), false);
  bo.open(file, A);
  assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'replace', 'outside', 'open']);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('rename 6: on Windows a list whose saves are each refused for a while waits about 1 s in all, not 1 s a save', () => {
  const { dir, file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  let since = 0; // each save is refused for its first 300 ms: five of them need 1.5 s, more than the one wait there is
  const eachForAWhile = () => { since ||= Date.now(); if (Date.now() - since < 300) return true; since = 0; return false; };
  let error;
  const { first } = renameRefused('win32', 'EPERM', eachForAWhile, () => assert.throws(() => bo.edit(doc, five(doc), A), (e) => { error = e.message; return true; }));
  const ms = Date.now() - first;
  assert.ok(ms >= 1000 && ms < 2000, `${ms} ms from the first refusal (another writer waits 2 s)`);
  const said = /^([1-4]) of 5 edits were written, the rest were not: edit is logged but the file could not be written \(EPERM: refused, rename .*\): open the file again$/.exec(error);
  assert.ok(said, error);
  const k = Number(said[1]);
  assert.deepEqual(written(file), [3, 4, 5, 6, 7].map((_, i) => i < k), `${k} written`);
  assert.deepEqual(fs.readdirSync(dir).sort(), ['doc.docx', 'store'], 'no temp file');
  assert.equal(fs.existsSync(lockOf(file)), false);
  bo.open(file, A);
  assert.deepEqual(logLines(file).map((l) => l.op), ['open', ...Array(k + 1).fill('replace'), 'outside', 'open']);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

/** A child that holds `file` open for writing until a save of ours has been refused (`refused` exists), then saves `theirs` through that handle. */
const SAVES = `
import fs from 'node:fs';
const [, file, theirs, ready, refused] = process.argv;
const sleep = (ms) => Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms);
const bytes = fs.readFileSync(theirs);
const fd = fs.openSync(file, 'r+');
fs.writeFileSync(ready, '');
for (const end = Date.now() + 20000; !fs.existsSync(refused); sleep(2)) if (Date.now() > end) process.exit(1);
fs.ftruncateSync(fd, 0);
fs.writeSync(fd, bytes, 0, bytes.length, 0);
sleep(100); // still open: a rename tried now is refused, so this save is there to be seen before one can land
fs.closeSync(fd);
`;
const onlyWindows = { skip: process.platform !== 'win32' && 'only Windows refuses to replace a file that another process has open' };
test('rename 7: another process saves through its open handle while our save is refused: its save stays', onlyWindows, async () => {
  const { dir, file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const [theirs, ready, refused] = ['theirs', 'ready', 'refused'].map((n) => path.join(dir, n));
  const bytes = miniDocx('<w:p><w:r><w:t>written by another program</w:t></w:r></w:p>');
  fs.writeFileSync(theirs, bytes);
  const child = spawn(process.execPath, ['--input-type=module', '-e', SAVES, file, theirs, ready, refused], { stdio: 'ignore' });
  const done = new Promise((r) => child.on('close', r));
  await until(() => fs.existsSync(ready), done);
  const rename = fs.renameSync;
  let refusals = 0; let error = 'the edit did not throw';
  fs.renameSync = (a, b) => { try { return rename(a, b); } catch (e) { refusals += 1; fs.writeFileSync(refused, ''); throw e; } }; // only counts: nothing is faked
  try { change(doc); } catch (e) { error = e.message; } finally { fs.renameSync = rename; fs.writeFileSync(refused, ''); }
  assert.equal(await done, 0);
  assert.ok(refusals >= 1, 'the rename was never refused: the case was not hit');
  assert.deepEqual(fs.readFileSync(file), bytes, 'their save is not overwritten');
  assert.equal(error, 'edit is logged but the file could not be written (file changed since open: open it again): open the file again');
  bo.open(file, A);
  assert.deepEqual(logLines(file).map((l) => l.op), ['open', 'replace', 'outside', 'open']);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

// ---- the lock is held only while writing: a list is worked out before it, and checked again under it
/** A child that opens `file` and edits three chunks, but stops right after `edit` has read the file (a stand-in for a long list being worked out) until `go` exists. */
const PAUSED = `
import fs from 'node:fs';
const bo = await import(process.argv[1]);
const [, , file, ready, go] = process.argv;
const doc = bo.open(file, { actor: 'agent:child' });
const read = fs.readFileSync;
let paused = false;
fs.readFileSync = (f, ...r) => {
  const out = read(f, ...r);
  if (!paused && f === doc.path) {
    paused = true;
    fs.writeFileSync(ready, '');
    for (const end = Date.now() + 20000; !fs.existsSync(go) && Date.now() < end;) Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 5);
  }
  return out;
};
try { bo.edit(doc, [3, 4, 5].map((i) => ({ op: 'replace', chunk: doc.ids[i].id, text: 'list edit ' + i })), { actor: 'agent:child' }); console.log(JSON.stringify({ ok: true })); }
catch (e) { console.log(JSON.stringify({ err: e.message })); }
`;
/** Run `meanwhile` while the child is between reading the file and writing; resolves with the child's result. */
async function whileWorkedOut(dir, file, meanwhile) {
  const ready = path.join(dir, 'paused');
  const go = path.join(dir, 'go');
  const c = spawn(process.execPath, ['--input-type=module', '-e', PAUSED, SRC, file, ready, go], { env: process.env });
  let out = ''; let err = '';
  c.stdout.on('data', (d) => { out += d; }); c.stderr.on('data', (d) => { err += d; });
  const done = new Promise((r) => c.on('close', () => r(out.trim() ? JSON.parse(out) : { err: `child died: ${err}` })));
  await until(() => fs.existsSync(ready), done);
  try { meanwhile(); } finally { fs.writeFileSync(go, ''); }
  return done;
}

test('plan 1: a list being worked out holds no lock: another process opens, cites and verifies, and the list is then written after its lines', async () => {
  const { dir, file } = sandbox(fixture('fixture'));
  bo.open(file, A);
  const res = await whileWorkedOut(dir, file, () => {
    assert.equal(fs.existsSync(lockOf(file)), false, 'no lock while the list is worked out');
    const doc = bo.open(file, A);
    bo.cite(doc, doc.ids[0].id, 'Fixture', A);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
  });
  assert.deepEqual(res, { ok: true }, 'an open and a cite change neither the file nor the root');
  assert.deepEqual(logLines(file).map((l) => [l.seq, l.op]), [[0, 'open'], [1, 'open'], [2, 'open'], [3, 'cite'], [4, 'replace'], [5, 'replace'], [6, 'replace']]);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

test('plan 2: a file or ledger changed while the list is worked out refuses the list: nothing is written, nothing is overwritten', async () => {
  const theirs = miniDocx('<w:p><w:r><w:t>written by another program</w:t></w:r></w:p>');
  const replace = (file) => { const doc = bo.open(file, A); bo.edit(doc, { op: 'replace', chunk: doc.ids[4].id, text: 'their edit' }, A); };
  const cases = [
    ['another bareoffice writer edits', replace, /^file changed since open/],
    ['another program writes the file', (file) => fs.writeFileSync(file, theirs), /^file changed since open/],
    // the file is as it was, only the ledger is ahead: a writer that stopped between its line and its file
    ['another writer logs and never writes the file', (file) => onRename((n, go) => { throw new Error('disk full'); }, () => assert.throws(() => replace(file), /could not be written/)), /^ledger moved on/],
  ];
  await Promise.all(cases.map(async ([name, meanwhile, why]) => {
    const { dir, file, home } = sandbox(fixture('fixture'));
    bo.open(file, A);
    let after;
    const res = await whileWorkedOut(dir, file, () => { process.env.BAREOFFICE_HOME = home; meanwhile(file); after = snap(file); });
    process.env.BAREOFFICE_HOME = home;
    assert.match(res.err ?? 'written', why, name);
    assert.deepEqual(snap(file), after, `${name}: nothing written after theirs`);
  }));
});
