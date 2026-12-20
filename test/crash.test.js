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
import { A, sandbox, docXml, logPath, logLines, filesUnder, fixture, refused, skipRoot, snap } from './helpers.js';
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
  assert.throws(() => writeAtomic(target, 'data'));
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
  while (!kids.every((c) => fs.existsSync(c.ready))) await new Promise((r) => setTimeout(r, 5));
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
  while (!fs.existsSync(ready)) await new Promise((r) => setTimeout(r, 2));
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
    while (!kids.every((c) => fs.existsSync(c.ready))) await new Promise((r) => setTimeout(r, 5));
    fs.writeFileSync(go, '');
    assert.deepEqual(await Promise.all(kids.map((c) => c.done)), [{ ok: true }, { ok: true }], `trial ${t}`);
    assert.deepEqual(logLines(file).map((l) => [l.seq, l.op]), [[0, 'open'], [1, 'open']], `trial ${t}: one seq 0, then the second open`);
    assert.deepEqual(bo.verify(file), { ok: true, problems: [] }, `trial ${t}`);
  }
});
