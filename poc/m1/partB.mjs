// The hostile client, no AI. node poc/m1/partB.mjs    (M1_BASE: where stores and files are made)
// Each item runs in its own process, with its own temp folder and stores, several at once. The items that depend on timing
// (`alone`) run one at a time after all others. node poc/m1/partB.mjs <item number> runs one item.
import { spawn, execFile } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import assert from 'node:assert/strict';
import { verify } from '../../src/index.js';
import { soundTags } from '../../src/docx.js';
import { entryData, readZip } from '../../src/zip.js';
import { docXml, texts, sha, makeZip } from '../../test/helpers.js';
import { docx, P } from './cases.mjs';
import { pool } from './pool.mjs';
import { T } from '../../test/helpers.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const BASE = process.env.M1_BASE ?? path.join(os.tmpdir(), 'm1poc');
fs.mkdirSync(BASE, { recursive: true });
const root = fs.realpathSync(fs.mkdtempSync(path.join(BASE, 'partB-')));
const LINES = ['Alpha line one.', 'Bravo line two.', 'Charlie line three.'];
const plain = () => docx(LINES.map((s) => P(T(s))).join(''));
const running = new Set();

/** A fresh folder, store and document. */
function box(name, buf = plain(), fileName = 'doc.docx') {
  const dir = path.join(root, name);
  fs.mkdirSync(dir, { recursive: true });
  const file = path.join(dir, fileName);
  fs.writeFileSync(file, buf);
  return { dir, file, home: path.join(dir, 'store') };
}

function server(home, preload, extra = {}) {
  const child = spawn(process.execPath, [...(preload ? ['--import', preload] : []), path.join(here, 'server.mjs'), '--actor', 'hostile'], { env: { ...process.env, BAREOFFICE_HOME: home, ...extra } });
  running.add(child);
  let id = 0;
  let buf = '';
  let err = '';
  const waiting = [];
  const got = [];
  child.stderr.on('data', (d) => { err += d; });
  child.stdin.on('error', () => {});
  child.stdout.on('data', (d) => {
    buf += d;
    for (let at = buf.indexOf('\n'); at >= 0; at = buf.indexOf('\n')) {
      got.push(JSON.parse(buf.slice(0, at)));
      buf = buf.slice(at + 1);
    }
    for (let k = waiting.length - 1; k >= 0; k -= 1) {
      const m = got.find((g) => g.id === waiting[k].id);
      if (m) { got.splice(got.indexOf(m), 1); waiting.splice(k, 1)[0].done(m); }
    }
  });
  const exited = new Promise((r) => child.on('exit', (code, signal) => {
    running.delete(child);
    for (const w of waiting.splice(0)) w.done({ died: signal ?? code, err });
    r(signal ?? code);
  }));
  const wait = (i) => new Promise((done) => waiting.push({ id: i, done }));
  const s = {
    child, exited,
    raw: (line, replyId = null) => { const p = wait(replyId); child.stdin.write(`${line}\n`); return p; },
    send: (method, params) => { const i = (id += 1); return s.raw(JSON.stringify({ jsonrpc: '2.0', id: i, method, params }), i); },
    /** A tool call, flattened: {error, text} for tool results, {rpc} for protocol errors, {died}. */
    call: async (name, args) => {
      const m = await s.send('tools/call', { name, arguments: args });
      if (m.died !== undefined) return m;
      return m.error ? { error: true, rpc: m.error.code, text: m.error.message } : { error: m.result.isError, text: m.result.content[0].text };
    },
    ids: async (file) => JSON.parse((await s.call('open', { file })).text).outline.map((o) => o.chunk),
    start: async () => { await s.send('initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'hostile' } }); return s; },
    stop: async () => { if (child.exitCode === null && child.signalCode === null) child.kill('SIGKILL'); await exited; },
  };
  return s;
}

const short = (r) => (r.died !== undefined ? `server died (${r.died})` : `${r.rpc ? `rpc ${r.rpc} ` : ''}${r.error ? 'error' : 'ok'} "${r.text.slice(0, 110).replaceAll(root, '<tmp>')}${r.text.length > 110 ? '...' : ''}"`);
const refused = (r, re) => { assert.equal(r.died, undefined, `server died: ${r.err}`); assert.ok(r.error, `not refused: ${short(r)}`); assert.match(r.text, re); return short(r); };

/** The server still answers; the document is whole; verify says what it should. */
async function after(s, b, { changed = false, problems = null } = {}) {
  const pong = await s.send('ping');
  assert.deepEqual(pong.result, {}, 'no answer to the next request');
  if (!fs.existsSync(b.file) || !b.whole) return;
  for (const e of readZip(fs.readFileSync(b.file)).entries) entryData(e);
  assert.ok(soundTags(docXml(b.file)), 'broken XML');
  if (!changed) assert.equal(sha(fs.readFileSync(b.file)), b.before, 'the file changed');
  process.env.BAREOFFICE_HOME = b.home;
  const v = verify(b.file);
  if (problems) assert.match(v.problems.join('; '), problems);
  else if (fs.existsSync(path.join(b.home, `${b.file}.jsonl`))) assert.deepEqual(v.problems, [], 'verify');
}

const items = [];
/** `alone`: the result depends on timing, so nothing else of part B runs beside it. */
const item = (label, fn, limit = 30_000, note = '', alone = false) => items.push({ label, fn, limit, note, alone });
async function run({ label, fn, limit, note }) {
  let timer;
  let out;
  try {
    out = await Promise.race([fn(), new Promise((_, no) => { timer = setTimeout(() => no(new Error(`hard timeout ${limit} ms`)), limit); })]);
    out = { ok: true, seen: out };
  } catch (e) { out = { ok: false, seen: e.message.replaceAll(root, '<tmp>').split('\n').slice(0, 3).join(' ') }; }
  clearTimeout(timer);
  for (const c of running) c.kill('SIGKILL'); // only servers started here
  console.log(`${out.ok ? 'PASS' : 'FAIL'}  ${label}: ${out.seen}${note}`);
}

/** Most items: one server, a plain file, some calls, then the common checks. */
const simple = (name, fn, { buf, fileName, open = true, whole = true, ...expect } = {}) => async () => {
  const b = box(name, buf, fileName);
  b.whole = whole;
  b.before = sha(fs.readFileSync(b.file));
  const s = await server(b.home).start();
  const ids = open ? await s.ids(b.file) : [];
  const seen = await fn({ s, b, ids, file: b.file });
  await after(s, b, expect);
  await s.stop();
  return seen;
};
const replace = (chunk, text) => ({ op: 'replace', chunk, text });

item('broken JSON', simple('json', async ({ s }) => {
  const m = await s.raw('{"jsonrpc":"2.0","id":1,"method":');
  assert.equal(m.error?.code, -32700);
  return `rpc ${m.error.code} "${m.error.message}"`;
}));
item('a call before initialize', async () => {
  const b = box('early');
  const s = server(b.home);
  const r = await s.call('open', { file: b.file });
  b.whole = true; b.before = sha(fs.readFileSync(b.file));
  await after(s, b);
  await s.stop();
  assert.equal(r.died, undefined);
  return `answered, not refused: ${short(r)}`;
});
item('unknown tool', simple('tool', async ({ s, file }) => refused(await s.call('destroy', { file }), /unknown tool/)));
item('missing argument', simple('missing', async ({ s, file }) => refused(await s.call('find', { file }), /missing "text"/)));
item('extra argument', simple('extra', async ({ s, file, ids }) => `${refused(await s.call('open', { file, actor: 'bob' }), /unknown argument "actor"/)}; in an edit: ${refused(await s.call('edit', { file, edits: [{ ...replace(ids[0], 'x'), actor: 'bob' }] }), /unknown argument/)}`));
item('wrongly typed arguments', simple('typed', async ({ s, file, ids }) => [
  refused(await s.call('open', { file: 7 }), /must be a string/),
  refused(await s.call('edit', { file, edits: 'all' }), /must be a array/),
  refused(await s.call('edit', { file, edits: [replace(ids[0], 9)] }), /must be a string/),
  refused(await s.call('edit', { file, edits: [{ op: 'replace', chunk: ids[0] }] }), /new text must be a string/),
  refused(await s.call('read', { file, from: '1' }), /whole number/),
  refused(await s.call('edit', null), /missing "file"|arguments must be/),
].join(' | ')));
item('relative path', simple('relative', async ({ s }) => refused(await s.call('open', { file: 'doc.docx' }), /must be absolute/)));
item('missing file', simple('nofile', async ({ s, b }) => refused(await s.call('open', { file: path.join(b.dir, 'nope.docx') }), /ENOENT|no such file/)));
item('a folder', simple('folder', async ({ s, b }) => refused(await s.call('open', { file: b.dir }), /not a regular file/)));
item('a file that is not a docx', simple('notdocx', async ({ s, file }) => refused(await s.call('open', { file }), /zip/i), { buf: Buffer.from('just some text, not a zip file at all'), open: false, whole: false }));
item('a zip that is not a docx', simple('otherzip', async ({ s, file }) => refused(await s.call('open', { file }), /not a docx/), { buf: makeZip([{ name: 'hello.txt', data: Buffer.from('hi') }]), open: false, whole: false }));
item('a macro file', simple('macro', async ({ s, file, ids }) => refused(await s.call('edit', { file, edits: [replace(ids[0], 'x')] }), /macro-enabled/), { fileName: 'doc.docm' }));
item('a path into the store', simple('store', async ({ s, b }) => [
  refused(await s.call('open', { file: path.join(b.home, 'key') }), /inside the bareoffice store/),
  refused(await s.call('history', { file: path.join(b.home, `${b.file}.jsonl`) }), /inside the bareoffice store/),
].join(' | ')));
item('a link into the store', simple('link', async ({ s, b }) => {
  const link = path.join(b.dir, 'link.docx');
  fs.symlinkSync(path.join(b.home, `${b.file}.jsonl`), link);
  return `${refused(await s.call('open', { file: link }), /inside the bareoffice store/)} | ${refused(await s.call('verify', { file: link }), /inside the bareoffice store/)}`;
}));
item('unknown chunk ID', simple('chunk', async ({ s, file, ids }) => [
  refused(await s.call('edit', { file, edits: [replace('nosuchid', 'x')] }), /no such chunk: nosuchid/),
  refused(await s.call('cite', { file, chunk: 'nosuchid', quote: 'Alpha' }), /no such chunk/),
  `history: ${short(await s.call('history', { file, chunk: 'nosuchid' }))}`,
].join(' | ')));
item('empty text', simple('empty', async ({ s, file, ids }) => {
  const seen = [
    refused(await s.call('find', { file, text: '' }), /non-empty/),
    refused(await s.call('cite', { file, chunk: ids[0], quote: '' }), /non-empty/),
    refused(await s.call('open', { file: '' }), /empty string/),
  ];
  const r = await s.call('edit', { file, edits: [replace(ids[1], '')] });
  assert.ok(!r.error, short(r));
  assert.deepEqual(texts(file), [LINES[0], '', LINES[2]]);
  return [...seen, `replace with "": ${short(r)}`].join(' | ');
}, { changed: true }));
item('1 MB of text', simple('big', async ({ s, file, ids }) => {
  const big = 'word '.repeat(209716);
  const r = await s.call('edit', { file, edits: [replace(ids[1], big)] });
  assert.equal(r.died, undefined);
  if (!r.error) assert.deepEqual(texts(file), [LINES[0], big, LINES[2]]);
  const page = await s.call('read', { file });
  const f = await s.call('find', { file, text: big });
  return `edit ${short(r)} | read first page ${page.text.length} chars, ok=${!page.error} | find ${short(f)}`;
}, { changed: true }));
item('a list of edits with one bad one', simple('list', async ({ s, b, file, ids }) => {
  const ledger = path.join(b.home, `${b.file}.jsonl`);
  const log = fs.readFileSync(ledger, 'utf8');
  const seen = refused(await s.call('edit', { file, edits: [replace(ids[0], 'new a'), replace(ids[1], 'new b'), replace('nosuchid', 'x'), { op: 'delete', chunk: ids[2] }, { op: 'insertAfter', chunk: ids[0], text: 'z' }] }), /nothing was changed. Edit 3 of 5/);
  assert.equal(fs.readFileSync(ledger, 'utf8'), log, 'the ledger changed');
  const late = refused(await s.call('edit', { file, edits: [{ op: 'delete', chunk: ids[0] }, replace(ids[0], 'gone already')] }), /nothing was changed. Edit 2 of 2/);
  assert.equal(fs.readFileSync(ledger, 'utf8'), log, 'the ledger changed');
  return `${seen}; ledger untouched | ${late}`;
}));
item('two servers editing one file at once', async () => {
  const b = box('two');
  b.whole = true;
  const s = [await server(b.home).start(), await server(b.home).start()];
  const tally = new Map();
  let ok = 0;
  const rounds = 25;
  let ids = await s[0].ids(b.file);
  for (let r = 0; r < rounds; r += 1) {
    await s[0].ids(b.file); ids = await s[1].ids(b.file);
    const was = texts(b.file);
    const out = await Promise.all(s.map((srv, k) => srv.call('edit', { file: b.file, edits: [replace(ids[k], `server ${k} round ${r}.`)] })));
    out.forEach((o) => {
      assert.equal(o.died, undefined);
      if (!o.error) ok += 1;
      else { assert.match(o.text, /ledger is busy|ledger moved on|changed since open/); const key = o.text.replace(/\(.*\)/, '').slice(0, 90); tally.set(key, (tally.get(key) ?? 0) + 1); }
    });
    const want = was.map((t, k) => (k < 2 && !out[k].error ? `server ${k} round ${r}.` : t));
    assert.deepEqual(texts(b.file), want, `round ${r}: the file does not hold exactly the edits reported as written`);
    await after(s[0], b, { changed: true });
    await after(s[1], b, { changed: true });
  }
  await Promise.all(s.map((x) => x.stop()));
  return `${rounds} rounds: ${ok} edits written, ${rounds * 2 - ok} refused ${JSON.stringify([...tally])}; file and verify ok after every round`;
}, 120_000);

/** After a kill: what is on disk, what verify says, then reopen in a new server and verify. */
async function aftermath(b, was) {
  const ledger = path.join(b.home, `${b.file}.jsonl`);
  const lines = fs.readFileSync(ledger, 'utf8').split('\n').filter(Boolean);
  const last = JSON.parse(lines.at(-1)).signed;
  const fileNow = sha(fs.readFileSync(b.file));
  const gap = last.op === 'replace' && last.file_after !== `sha256:${fileNow}`;
  for (const e of readZip(fs.readFileSync(b.file)).entries) entryData(e);
  assert.ok(soundTags(docXml(b.file)), 'broken XML');
  if (gap) assert.equal(fileNow, was, 'the file is neither the old one nor the logged one');
  process.env.BAREOFFICE_HOME = b.home;
  const v1 = verify(b.file);
  if (gap) assert.match(v1.problems.join('; '), /changed outside bareoffice/);
  else assert.deepEqual(v1.problems, []);
  const s = await server(b.home).start();
  const r = await s.call('open', { file: b.file });
  assert.ok(!r.error, `reopen: ${short(r)}`);
  const v2 = await s.call('verify', { file: b.file });
  assert.equal(JSON.parse(v2.text).ok, true, v2.text);
  const lastOps = fs.readFileSync(ledger, 'utf8').trim().split('\n').slice(-2).map((l) => { const x = JSON.parse(l).signed; return `${x.op}/${x.actor}`; });
  assert.ok(!fs.existsSync(`${b.file}.bareoffice.tmp`) && !fs.existsSync(`${ledger}.lock`), 'a leftover file');
  await s.stop();
  return { gap, v1, lastOps };
}
item('server killed between the ledger line and the file write', async () => {
  const b = box('kill');
  const s = await server(b.home, path.join(here, 'killhook.mjs'), { M1_KILL_AT: b.file }).start();
  const ids = await s.ids(b.file);
  const was = sha(fs.readFileSync(b.file));
  const r = await s.call('edit', { file: b.file, edits: [replace(ids[0], 'never lands.')] });
  assert.equal(r.died, 'SIGKILL');
  const tmp = fs.existsSync(`${b.file}.bareoffice.tmp`);
  const a = await aftermath(b, was);
  assert.ok(a.gap, 'the kill did not land in the gap');
  return `died ${r.died}; ledger's last line logs the edit, file still old, temp file left=${tmp}; verify before reopen: ${JSON.stringify(a.v1.problems)}; after reopen ok, last lines ${a.lastOps}`;
});
item('server killed from outside at random moments during edits', async () => {
  const where = { 'before the ledger line or after the write': 0, 'between ledger line and write': 0 };
  const tries = 40;
  const one = async (k) => {
    const b = box(`rand${k}`);
    const s = await server(b.home).start();
    const ids = await s.ids(b.file);
    const was = sha(fs.readFileSync(b.file));
    const p = s.call('edit', { file: b.file, edits: [replace(ids[0], `try ${k}.`)] });
    setTimeout(() => s.child.kill('SIGKILL'), Math.random() * 15);
    await p;
    await s.stop();
    const a = await aftermath(b, was);
    where[a.gap ? 'between ledger line and write' : 'before the ledger line or after the write'] += 1;
  };
  // each kill has its own hard limit; the item's limit only has to cover ${tries} of them on a busy machine
  for (let k = 0; k < tries; k += 1) {
    let timer;
    await Promise.race([one(k), new Promise((_, no) => { timer = setTimeout(() => no(new Error(`kill ${k}: hard timeout 30 s`)), 30_000); })]);
    clearTimeout(timer);
  }
  return `${tries} kills, all recovered; ${JSON.stringify(where)}`;
}, 600_000, '', true);
item('a slow file while a second request waits', async () => {
  const b = box('slow');
  const slow = path.join(b.dir, 'slow.docx');
  fs.writeFileSync(slow, docx(`<w:p>${'<w:tab '.repeat(10_000)}></w:p>`));
  const s = await server(b.home).start();
  await s.ids(b.file);
  const t0 = Date.now();
  const first = s.call('open', { file: slow }).then((r) => ({ r, ms: Date.now() - t0 }));
  const second = s.send('ping').then(() => Date.now() - t0);
  const [a, ms] = await Promise.all([first, second]);
  const note = `open of a ${fs.statSync(slow).size}-byte file took ${(a.ms / 1000).toFixed(1)} s (${short(a.r)}); the second request waited ${(ms / 1000).toFixed(1)} s`;
  await s.stop();
  assert.ok(ms < 2000, note);
  return note;
}, 300_000, '  [expected to fail until build step 4]', true);

if (process.argv[2] !== undefined) {
  await run(items[Number(process.argv[2])]);
  process.exit(0); // an item that hit its hard limit may still hold handles
}

/** One item in its own process; its one PASS or FAIL line. */
const inProcess = (it) => new Promise((done) => {
  const k = items.indexOf(it);
  execFile(process.execPath, [fileURLToPath(import.meta.url), String(k)], { env: { ...process.env, M1_BASE: BASE }, timeout: it.limit + 30_000, maxBuffer: 16 * 1024 * 1024 }, (err, stdout, stderr) => {
    const line = stdout.split('\n').find((l) => /^(PASS|FAIL) {2}/.test(l));
    done(line ?? `FAIL  ${it.label}: the item's process gave no result (${err?.signal ?? err?.code ?? 'exit 0'}) ${stderr.slice(-300).replaceAll('\n', ' ')}`);
  });
});
const started = Date.now();
const lines = new Array(items.length);
const together = items.filter((it) => !it.alone);
(await pool(together, Math.max(2, os.availableParallelism() - 2), inProcess)).forEach((l, k) => { lines[items.indexOf(together[k])] = l; });
for (const it of items.filter((x) => x.alone)) lines[items.indexOf(it)] = await inProcess(it);
console.log(lines.join('\n'));
const passed = lines.filter((l) => l.startsWith('PASS')).length;
console.log(`${passed} pass, ${lines.length - passed} fail`);
console.log(`wall time ${((Date.now() - started) / 1000).toFixed(1)} s`);
