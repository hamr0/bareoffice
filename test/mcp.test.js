// The MCP server, run as the real process over stdio (PRD 7.1 step 3): the hostile client of part B, --folder, start-up,
// paging and the answer of `edit`. Every test has its own folder, store and servers, so they all run at the same time;
// anything that reads a store from this process does it inside at(), which names that test's store.
import { describe, test, after } from 'node:test';
import assert from 'node:assert/strict';
import { spawn, execFile } from 'node:child_process';
import { Worker } from 'node:worker_threads';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import * as bo from '../src/index.js';
import { createTools, FREE, WRITING, STOPPED, UNTRUSTED } from '../src/mcp/tools.js';
import { soundTags } from '../src/docx.js';
import { entryData, readZip } from '../src/zip.js';
import { sandbox, tmp, miniDocx, makeZip, bodyXml, patchCentral, texts, docXml, logPath, logLines, filesUnder, snap, sha, T } from './helpers.js';

const SERVER = fileURLToPath(new URL('../src/mcp/server.js', import.meta.url));
const running = new Set();
after(() => { for (const c of running) c.kill('SIGKILL'); }); // only servers started here

const P = (t) => `<w:p>${T(t)}</w:p>`;
const docx = (...lines) => miniDocx(lines.map(P).join(''));
const LINES = ['Alpha line one.', 'Bravo line two.', 'Charlie line three.'];
const replace = (chunk, text) => ({ op: 'replace', chunk, text });

/** `history`'s counts: all four, zeros included. */
const tally = (some) => ({ edits: 0, opens: 0, quotes: 0, outsideChanges: 0, ...some });
/** The XML of each paragraph of the body, for documents with no nested ones. */
const paraXml = (file) => docXml(file).match(/<w:p>.*?<\/w:p>/g);
/** A fresh folder, store and document. */
const box = (buf = docx(...LINES), name = 'doc.docx') => sandbox(buf, name);
/** Run `fn` with this process looking at the store of `b`. `fn` must be synchronous. */
const at = (b, fn) => { process.env.BAREOFFICE_HOME = b.home; return fn(); };
const verified = (b) => at(b, () => bo.verify(b.file));
/** A module for --import, to make something happen inside the server. */
function hook(code) {
  const f = path.join(tmp(), 'hook.mjs');
  fs.writeFileSync(f, `import fs from 'node:fs';\n${code}\n`);
  return pathToFileURL(f).href;
}

/** Code for a preload giving the server's calls these limits (D40), in order; the last one stays. */
const LIMITS = (...ms) => `const ms = ${JSON.stringify(ms)};
Object.defineProperty(globalThis, 'bareofficeTestLimitMs', { get: () => (ms.length > 1 ? ms.shift() : ms[0]) });`;
const limits = (...ms) => hook(LIMITS(...ms));
/** Code for a preload: hold the thread. */
const HOLD = 'const hold = (ms) => Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms);';
/**
 * Code for a preload: reading a file named slow.docx holds its thread for 60 s, far longer than any limit here, and says so
 * first. It waits in short steps, so that a stopped worker can be ended.
 */
const SLOW = `${HOLD}
const read = fs.readFileSync;
let held = false; // once a thread: one call reads the file more than once
fs.readFileSync = (f, ...a) => {
  if (!held && String(f).endsWith('slow.docx')) { held = true; fs.writeSync(2, 'reading\\n'); for (const end = Date.now() + 60_000; Date.now() < end;) hold(50); }
  return read(f, ...a);
};`;
/** A second file beside the one of `b`, in the same folder and store. */
const beside = (b, name, buf) => { const f = path.join(path.dirname(b.file), name); fs.writeFileSync(f, buf); return f; };
/** No lock, key lock or temp file in the store or beside the document. */
const noLeftovers = (b) => assert.deepEqual([...filesUnder(b.home), ...fs.readdirSync(path.dirname(b.file))].filter((f) => /\.(lock|tmp)$/.test(f)), []);
/** Wait until the server has printed `text` to stderr. */
const said = async (s, text) => { while (!s.stderr().includes(text)) { assert.equal(s.child.exitCode, null, s.stderr()); await new Promise((r) => setTimeout(r, 5)); } };
const posix = { skip: process.platform === 'win32' && 'Windows has no signals to catch' };

/** A server on the store of `b` and a client for it. */
function server(b, { args = ['--actor', 'hostile'], preload, env = {} } = {}) {
  const child = spawn(process.execPath, [...(preload ? ['--import', preload] : []), SERVER, ...args], { env: { ...process.env, BAREOFFICE_HOME: b.home, ...env } });
  running.add(child);
  let id = 0;
  let buf = '';
  let err = '';
  const waiting = new Map();
  const unasked = []; // replies with no id of ours: parse errors, batches
  const noise = []; // anything on stdout that is not a protocol message
  child.stderr.on('data', (d) => { err += d; });
  child.stdin.on('error', () => {});
  child.stdout.setEncoding('utf8');
  child.stdout.on('data', (d) => {
    buf += d;
    for (let n = buf.indexOf('\n'); n >= 0; n = buf.indexOf('\n')) {
      const line = buf.slice(0, n);
      buf = buf.slice(n + 1);
      let m;
      try { m = JSON.parse(line); } catch { noise.push(line); continue; }
      if (![m].flat().every((x) => x?.jsonrpc === '2.0')) noise.push(line);
      const w = waiting.get(m.id ?? null);
      if (w) { waiting.delete(m.id ?? null); w(m); } else unasked.push(m);
    }
  });
  const exited = new Promise((r) => child.on('close', (code, signal) => {
    running.delete(child);
    for (const w of waiting.values()) w({ died: signal ?? code, err });
    r(signal ?? code);
  }));
  const reply = (i) => new Promise((done) => waiting.set(i, done));
  const s = {
    child, exited, unasked,
    stderr: () => err,
    /** Write one line as it is; resolves with the reply that has `replyId`. */
    raw: (line, replyId = null) => { const p = reply(replyId); child.stdin.write(`${line}\n`); return p; },
    send: (method, params) => { const i = (id += 1); return s.raw(JSON.stringify({ jsonrpc: '2.0', id: i, method, params }), i); },
    /** A tool call, flattened: {error, text, data} for tool results, {rpc, text} for protocol errors, {died}. */
    call: async (name, a) => {
      const m = await s.send('tools/call', { name, arguments: a });
      if (m.died !== undefined) return m;
      if (m.error) return { error: true, rpc: m.error.code, text: m.error.message };
      const { isError, content: [{ text }] } = m.result;
      return { error: isError, text, ...(isError ? {} : { data: JSON.parse(text) }) };
    },
    /** A call that must work. */
    ok: async (name, a) => {
      const r = await s.call(name, a);
      assert.equal(r.error, false, `${name}: ${r.text ?? `server died (${r.died}) ${r.err}`}`);
      return r.data;
    },
    /** A call that must be refused by the tool, the server living on. */
    no: async (name, a, re) => {
      const r = await s.call(name, a);
      assert.ok(r.died === undefined && !r.rpc && r.error, `not a refusal: ${JSON.stringify(r).slice(0, 300)}`);
      assert.match(r.text, re);
      return r.text;
    },
    open: async (file) => (await s.ok('open', { file })).outline.map((o) => o.chunk),
    start: async () => { await s.send('initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'hostile' } }); return s; },
    stop: async () => {
      child.stdin.end();
      const code = await exited;
      assert.deepEqual(noise, [], 'stdout holds something that is not a protocol message');
      assert.equal(buf, '', 'stdout ends in half a line');
      return code;
    },
  };
  return s;
}

/** The server still answers, and the document is whole, unchanged unless `changed`, and verifies. */
async function sound(s, b, { changed = false, before = null } = {}) {
  assert.deepEqual((await s.send('ping')).result, {}, 'no answer to the next request');
  for (const e of readZip(fs.readFileSync(b.file)).entries) entryData(e);
  assert.ok(soundTags(docXml(b.file)), 'broken XML');
  if (!changed) assert.equal(sha(fs.readFileSync(b.file)), before, 'the file changed');
  if (at(b, () => fs.existsSync(logPath(b.file)))) assert.deepEqual(verified(b), { ok: true, problems: [] });
}
/** One server on a fresh box; `fn` makes its calls; then the common checks. */
async function session(fn, { buf, name, open = true, changed = false, ...options } = {}) {
  const b = box(buf, name);
  const before = sha(fs.readFileSync(b.file));
  const s = await server(b, options).start();
  const ids = open ? await s.open(b.file) : [];
  await fn({ s, b, ids, file: b.file });
  await sound(s, b, { changed, before });
  assert.equal(await s.stop(), 0);
}

describe('mcp', { concurrency: true, timeout: 180_000 }, () => {
  test('the tools are the library\'s functions, one each, and the server lists them as written', async () => {
    const names = Object.keys(bo).sort();
    assert.deepEqual(createTools({ actor: 'a' }).map((t) => t.name).sort(), names, 'a function with no tool, or the reverse');
    await session(async ({ s }) => {
      const { tools } = (await s.send('tools/list')).result;
      assert.deepEqual(tools.map((t) => t.name).sort(), names);
      for (const t of tools) {
        assert.deepEqual(Object.keys(t).sort(), ['description', 'inputSchema', 'name'], t.name);
        assert.equal(t.inputSchema.additionalProperties, false, t.name);
        assert.ok(!('actor' in t.inputSchema.properties), `${t.name} takes an actor`);
        assert.equal(t.description.includes(UNTRUSTED), t.name !== 'verify', `${t.name}: the untrusted-data sentence`);
      }
      assert.equal(tools.find((t) => t.name === 'edit').inputSchema.properties.edits.items.additionalProperties, false);
      const init = (await s.send('initialize', { protocolVersion: '1999-01-01' })).result;
      assert.equal(init.protocolVersion, '2025-11-25');
      assert.equal(init.serverInfo.version, JSON.parse(fs.readFileSync(new URL('../package.json', import.meta.url))).version);
      assert.ok(init.instructions.includes(UNTRUSTED));
    }, { open: false });
  });

  test('the edit description says what a replace keeps', () => {
    const edit = createTools({ actor: 'x' }).find((t) => t.name === 'edit');
    assert.match(edit.description, / In a replace, the words left unchanged keep their look \(bold, colour, size\)\. /);
  });

  test('find answers with the hits and their number: a paragraph counts once', () => {
    const b = box(docx('one fee, two fee', 'nothing here', 'the fee'));
    at(b, () => {
      const tools = Object.fromEntries(createTools({ actor: 'agent' }).map((t) => [t.name, t.run]));
      const [one, , three] = tools.open({ file: b.file }).outline.map((o) => o.chunk);
      assert.deepEqual(tools.find({ file: b.file, text: 'fee' }), { total: 2, hits: [{ chunk: one, addr: 'p:1', at: 4 }, { chunk: three, addr: 'p:3', at: 4 }] });
      assert.deepEqual(tools.find({ file: b.file, text: 'Fee' }), { total: 0, hits: [] });
    });
  });

  test('Track Changes on: open and edit say so, and a struck-out paragraph is in "changed"', () => {
    const settings = [{ name: 'word/settings.xml', data: Buffer.from('<w:settings><w:trackRevisions/></w:settings>') }];
    const b = box(miniDocx(LINES.map(P).join(''), {}, settings));
    at(b, () => {
      const tools = Object.fromEntries(createTools({ actor: 'agent' }).map((t) => [t.name, t.run]));
      const opened = tools.open({ file: b.file });
      assert.equal(opened.trackChanges, true);
      assert.equal(opened.note, 'Track Changes is on in this document: edits are made as tracked changes and wait until a person accepts or rejects them in Word.');
      const [one, two] = opened.outline.map((o) => o.chunk);
      const done = tools.edit({ file: b.file, edits: [replace(one, 'Alpha line 1.'), { op: 'delete', chunk: two }] });
      assert.equal(done.note, 'These edits were written as tracked changes and now wait for a person to accept or reject them in Word. Tell the user so.');
      assert.deepEqual(done.changed, [{ chunk: one, addr: 'p:1', starts: 'Alpha line 1.' }, { chunk: two, addr: 'p:2', starts: '', struckOut: true }]);
      assert.throws(() => tools.edit({ file: b.file, edits: [replace(two, 'x')] }), { message: 'edit 1 of 1: the paragraph has an earlier tracked change made by bareoffice, waiting to be accepted or rejected in Word: edit refused; other paragraphs can be edited' });
    });
  });

  test('Track Changes off: nothing new in the answers of open and edit', () => {
    const b = box();
    at(b, () => {
      const tools = Object.fromEntries(createTools({ actor: 'agent' }).map((t) => [t.name, t.run]));
      const opened = tools.open({ file: b.file });
      assert.deepEqual(Object.keys(opened), ['paragraphs', 'readOnly', 'outline', 'loggedAs']);
      const done = tools.edit({ file: b.file, edits: [{ op: 'delete', chunk: opened.outline[1].chunk }] });
      assert.deepEqual(done, { written: 1, changed: [], loggedAs: 'agent' });
    });
  });

  test('a plain job: open, find, cite, check the quote, edit, verify, history, all under the start-up name', () => session(async ({ s, file, b }) => {
    const opened = await s.ok('open', { file });
    assert.deepEqual([opened.paragraphs, opened.readOnly, opened.loggedAs, opened.note], [3, false, 'hostile', undefined]);
    assert.deepEqual(opened.outline.map((o) => [o.addr, o.starts]), LINES.map((t, i) => [`p:${i + 1}`, t]));
    const { hits: [hit] } = await s.ok('find', { file, text: 'Bravo' });
    const citation = await s.ok('cite', { file, chunk: hit.chunk, quote: 'line two' });
    assert.deepEqual(await s.ok('checkCite', { citation }), { ok: true });
    assert.deepEqual(await s.ok('checkCite', { citation: { ...citation, quote: 'line six' } }), { ok: false });
    assert.equal((await s.ok('edit', { file, edits: [replace(hit.chunk, 'Bravo line 2.')] })).loggedAs, 'hostile');
    assert.deepEqual((await s.ok('read', { file })).paragraphs.map((p) => p.text), [LINES[0], 'Bravo line 2.', LINES[2]]);
    assert.deepEqual(await s.ok('verify', { file }), { ok: true, problems: [] });
    const { total, events } = await s.ok('history', { file });
    assert.deepEqual([total, events.map((e) => e.op), [...new Set(events.map((e) => e.actor))]], [3, ['open', 'cite', 'replace'], ['hostile']]);
    assert.equal(at(b, () => logLines(file)).at(-1).actor, 'hostile');
  }, { open: false, changed: true }));

  test('broken JSON, an unknown method, a notification, a batch and an oversized line', () => session(async ({ s }) => {
    assert.equal((await s.raw('{"jsonrpc":"2.0","id":1,"method":')).error.code, -32700);
    assert.equal((await s.send('resources/list')).error.code, -32601);
    assert.equal((await s.raw('{"id":7}', 7)).error.code, -32600);
    assert.equal((await s.raw('[]')).error.code, -32600);
    s.child.stdin.write('{"jsonrpc":"2.0","method":"notifications/initialized"}\n\n');
    assert.equal((await s.raw('[{"jsonrpc":"2.0","id":"a","method":"ping"},{"jsonrpc":"2.0","method":"x"}]')).length, 1);
    assert.equal((await s.raw(`"${'x'.repeat(64 * 1024 * 1024)}"`)).error.message, 'request too large');
  }, { open: false }));

  test('a call before initialize is answered', async () => {
    const b = box();
    const s = server(b);
    await s.ok('open', { file: b.file });
    assert.equal(await s.stop(), 0);
    assert.deepEqual(verified(b), { ok: true, problems: [] });
  });

  test('unknown tool; missing, extra and wrongly typed arguments', () => session(async ({ s, file, ids }) => {
    for (const [name, a] of [['destroy', { file }], ['toString', {}]]) {
      const r = await s.call(name, a);
      assert.deepEqual([r.rpc, r.text], [-32602, `unknown tool: ${name}`]);
    }
    assert.equal((await s.call('open', 'x')).rpc, -32602);
    await s.no('find', { file }, /^missing "text"$/);
    await s.no('edit', null, /^missing "file"$/);
    await s.no('open', { file, actor: 'bob' }, /^unknown argument "actor"$/);
    await s.no('open', JSON.parse(`{"file":${JSON.stringify(file)},"__proto__":1}`), /unknown argument "__proto__"/);
    await s.no('edit', { file, edits: [{ ...replace(ids[0], 'x'), actor: 'bob' }] }, /^unknown argument "actor"$/);
    await s.no('open', { file: 7 }, /must be a string/);
    await s.no('edit', { file, edits: 'all' }, /^"edits" must be a list$/);
    await s.no('edit', { file, edits: ['all'] }, /^"edits"\[0\] must be an object$/);
    await s.no('edit', { file, edits: [] }, /needs at least 1/);
    await s.no('edit', { file, edits: [replace(ids[0], 9)] }, /must be a string/);
    await s.no('edit', { file, edits: [{ op: 'move', chunk: ids[0] }] }, /must be one of/);
    await s.no('edit', { file, edits: [{ op: 'replace', chunk: ids[0] }] }, /new text must be a string/);
    await s.no('read', { file, from: '1' }, /whole number/);
    await s.no('read', { file, from: 0 }, /at least 1/);
    await s.no('history', { file, from: 1.5 }, /whole number/);
    await s.no('checkCite', { citation: 'x' }, /must be an object/);
  }));

  test('bad paths: relative, missing, a folder, into the store, through a link into it', () => session(async ({ s, b, file }) => {
    await s.no('open', { file: 'doc.docx' }, /must be absolute/);
    await s.no('open', { file: '' }, /empty string/);
    await s.no('open', { file: path.join(b.dir, 'nope.docx') }, /ENOENT|no such file/);
    await s.no('open', { file: b.dir }, /not a regular file/);
    await s.no('open', { file: path.join(b.home, 'key') }, /inside the bareoffice store/);
    await s.no('history', { file: at(b, () => logPath(file)) }, /inside the bareoffice store/);
    const link = path.join(b.dir, 'link');
    fs.symlinkSync(b.home, link, 'junction'); // a junction needs no rights on Windows; elsewhere the type is ignored
    await s.no('open', { file: path.join(link, 'key') }, /inside the bareoffice store/);
    await s.no('verify', { file: path.join(link, 'key') }, /inside the bareoffice store/);
    await s.no('history', { file: path.join(b.dir, 'nope.docx') }, /no log for this file/);
  }));

  test('a file that is not a docx, a zip that is not one, a docx with a character reference beyond Unicode', async () => {
    for (const [buf, why] of [[Buffer.from('just some text, not a zip file at all'), /zip/i], [makeZip([{ name: 'hello.txt', data: Buffer.from('hi') }]), /not a docx/], [docx('a&#x110000;b'), /^bad character reference in word\/document\.xml$/]]) {
      const b = box(buf);
      const s = await server(b).start();
      await s.no('open', { file: b.file }, why);
      assert.deepEqual(fs.readFileSync(b.file), buf);
      assert.equal(await s.stop(), 0);
    }
  });

  test('a macro file opens read only and refuses an edit', () => session(async ({ s, file, ids }) => {
    assert.equal((await s.ok('open', { file })).readOnly, true);
    await s.no('edit', { file, edits: [replace(ids[0], 'x')] }, /macro-enabled/);
  }, { name: 'doc.docm' }));

  test('no file is open until open says so; unknown chunk; empty text; a long message is cut', () => session(async ({ s, file }) => {
    for (const [name, a] of [['read', {}], ['find', { text: 'a' }], ['edit', { edits: [replace('x', 'y')] }], ['cite', { chunk: 'x', quote: 'a' }]]) {
      await s.no(name, { file, ...a }, /^this file is not open: call open first$/);
    }
    const ids = await s.open(file);
    await s.no('edit', { file, edits: [replace('nosuchid', 'x')] }, /no such chunk: nosuchid/);
    await s.no('cite', { file, chunk: 'nosuchid', quote: 'Alpha' }, /no such chunk/);
    // nothing for the chunk is not an empty log: the note says so, and how long the log is
    const note = (n) => ({ total: 0, counts: tally(), events: [], note: `nothing is logged for this chunk; the log of the whole document has ${n} (call history without "chunk")` });
    assert.deepEqual(await s.ok('history', { file, chunk: 'nosuchid' }), note('1 event'));
    await s.ok('cite', { file, chunk: (await s.open(file))[0], quote: 'Alpha' });
    assert.deepEqual(await s.ok('history', { file, chunk: 'nosuchid' }), note('3 events'));
    assert.equal('note' in await s.ok('history', { file }), false);
    await s.no('find', { file, text: '' }, /non-empty/);
    await s.no('cite', { file, chunk: ids[0], quote: '' }, /non-empty/);
    assert.equal((await s.no('cite', { file, chunk: 'z'.repeat(5000), quote: 'a' }, /no such chunk/)).length, 2000);
    await s.ok('edit', { file, edits: [replace(ids[1], '')] });
    assert.deepEqual(texts(file), [LINES[0], '', LINES[2]]);
  }, { open: false, changed: true }));

  test('1 MB of text is written, read back and found', () => session(async ({ s, file, ids }) => {
    const big = 'word '.repeat(209716);
    await s.ok('edit', { file, edits: [replace(ids[1], big)] });
    assert.deepEqual(texts(file), [LINES[0], big, LINES[2]]);
    const first = await s.ok('read', { file });
    assert.deepEqual([first.paragraphs.length, first.next, first.total], [1, 2, 3]);
    assert.equal((await s.ok('read', { file, from: 2 })).paragraphs[0].text, big);
    assert.equal((await s.ok('find', { file, text: big })).total, 1);
  }, { changed: true, preload: limits(60_000) })); // the limit is not the point, and a busy machine can take long over 1 MB

  test('a list of edits with one bad one writes nothing', () => session(async ({ s, b, file, ids }) => {
    const before = at(b, () => snap(file));
    await s.no('edit', { file, edits: [replace(ids[0], 'new a'), replace(ids[1], 'new b'), replace('nosuchid', 'x'), { op: 'delete', chunk: ids[2] }] }, /^edit 3 of 4: no such chunk/);
    await s.no('edit', { file, edits: [{ op: 'delete', chunk: ids[0] }, replace(ids[0], 'gone already')] }, /^edit 2 of 2: /);
    assert.deepEqual(at(b, () => snap(file)), before);
  }));

  test('50 edits in a call are taken, 51 are not', () => session(async ({ s, file, ids }) => {
    const add = (n) => Array.from({ length: n }, (_, i) => ({ op: 'insertBefore', chunk: ids[0], text: `added ${i}` }));
    await s.no('edit', { file, edits: add(51) }, /takes at most 50 items/);
    assert.equal(texts(file).length, 3);
    const r = await s.ok('edit', { file, edits: add(50) });
    assert.deepEqual([r.written, r.changed.length, texts(file).length], [50, 50, 53]);
  }, { changed: true }));

  test('the edit answer: every added or changed paragraph that is still there, in document order, at its new address', () => session(async ({ s, file, ids }) => {
    const long = `Two, ${'x'.repeat(100)}`;
    const r = await s.ok('edit', { file, edits: [
      { op: 'insertAfter', chunk: ids[5], text: 'at the end' },
      { op: 'insertAfter', chunk: ids[0], text: 'C' }, { op: 'insertAfter', chunk: ids[0], text: 'B' }, { op: 'insertAfter', chunk: ids[0], text: 'A' },
      replace(ids[2], 'three, first try'), replace(ids[2], 'three, second try'),
      replace(ids[4], 'replaced, then deleted'), { op: 'delete', chunk: ids[4] },
      replace(ids[1], long),
      { op: 'insertBefore', chunk: ids[0], text: 'title' },
    ] });
    assert.deepEqual(texts(file), ['title', 'one', 'A', 'B', 'C', long, 'three, second try', 'four', 'six', 'at the end']);
    assert.equal(r.written, 10);
    assert.deepEqual(r.changed.map((c) => [c.addr, c.starts]), [['p:1', 'title'], ['p:3', 'A'], ['p:4', 'B'], ['p:5', 'C'], ['p:6', long.slice(0, 60)], ['p:7', 'three, second try'], ['p:10', 'at the end']]);
    const all = (await s.ok('read', { file })).paragraphs;
    for (const c of r.changed) assert.equal(all[Number(c.addr.slice(2)) - 1].chunk, c.chunk, c.addr);
    assert.deepEqual(r.changed.filter((c) => ids.includes(c.chunk)).map((c) => c.chunk), [ids[1], ids[2]]);
  }, { buf: docx('one', 'two', 'three', 'four', 'five', 'six'), changed: true }));

  test('move: the answer gives the new address, history has the anchor and both places, the file keeps the paragraph', () => session(async ({ s, file, ids }) => {
    const tool = (await s.send('tools/list')).result.tools;
    const edit = tool.find((t) => t.name === 'edit');
    assert.match(edit.description, /moveAfter \/ moveBefore: put paragraph "chunk" right after or before paragraph "anchor"; it keeps its ID, history and look, so reorder by moving, never by delete and retype\./);
    assert.match(edit.description, /several moveAfter on one anchor do the same/);
    assert.match(tool.find((t) => t.name === 'history').description, /"total" counts every event, "counts" how many of each kind\./);
    const raw = paraXml(file);
    const move = (op, chunk, anchor) => ({ op, chunk, anchor });
    const r = await s.ok('edit', { file, edits: [move('moveAfter', ids[0], ids[3])] });
    assert.deepEqual(r, { written: 1, changed: [{ chunk: ids[0], addr: 'p:4', starts: 'one' }], loggedAs: 'hostile' });
    assert.deepEqual(paraXml(file), [raw[1], raw[2], raw[3], raw[0]]);
    // moved and replaced in one call, either way round; two moveAfter on one anchor land in reverse order
    const both = await s.ok('edit', { file, edits: [replace(ids[1], 'TWO'), move('moveBefore', ids[1], ids[0]), move('moveAfter', ids[2], ids[0]), move('moveAfter', ids[3], ids[0]), replace(ids[2], 'THREE')] });
    assert.deepEqual(both.changed.map((c) => [c.chunk, c.addr, c.starts]), [[ids[1], 'p:1', 'TWO'], [ids[3], 'p:3', 'four'], [ids[2], 'p:4', 'THREE']]);
    assert.deepEqual(texts(file), ['TWO', 'one', 'four', 'THREE']);
    const h = await s.ok('history', { file, chunk: ids[0] });
    assert.deepEqual(h.events.map((e) => [e.op, e.anchor, e.changes.map((c) => c.addr)]), [['moveAfter', ids[3], ['p:1', 'p:4']]]);
    assert.deepEqual(h.counts, tally({ edits: 1 }));
    await s.no('edit', { file, edits: [{ ...replace(ids[0], 'x'), anchor: ids[1] }] }, /^edit 1 of 1: "anchor" is only for moveAfter and moveBefore, not replace$/);
    await s.no('edit', { file, edits: [{ ...move('moveAfter', ids[0], ids[1]), text: 'x' }] }, /^edit 1 of 1: moveAfter takes no "text": the paragraph moves as it is$/);
    await s.no('edit', { file, edits: [{ op: 'moveBefore', chunk: ids[0] }] }, /^edit 1 of 1: moveBefore needs "anchor"/);
    await s.no('edit', { file, edits: [move('moveAfter', ids[0], ids[0])] }, /^edit 1 of 1: edit changes nothing$/);
  }, { buf: docx('one', 'two', 'three', 'four'), changed: true }));

  test('history counts: all four kinds over the whole log, zeros included; an open line carries the version', () => session(async ({ s, b, file }) => {
    fs.writeFileSync(file, docx('Alpha typed in Word.', 'Bravo.'));
    const ids = await s.open(file);
    await s.ok('cite', { file, chunk: ids[0], quote: 'Word' });
    await s.ok('edit', { file, edits: [replace(ids[1], 'Bravo!'), { op: 'moveBefore', chunk: ids[1], anchor: ids[0] }] });
    const all = await s.ok('history', { file });
    assert.deepEqual([all.total, all.counts], [6, tally({ opens: 2, outsideChanges: 1, quotes: 1, edits: 2 })]);
    assert.deepEqual((await s.ok('history', { file, from: 6 })).counts, all.counts);
    assert.deepEqual((await s.ok('history', { file, chunk: ids[1] })).counts, tally(at(b, () => bo.history(file, ids[1])).length === 3 ? { outsideChanges: 1, edits: 2 } : { edits: 2 }));
    assert.deepEqual(all.events.map((e) => e.version).filter(Boolean), Array(2).fill(JSON.parse(fs.readFileSync(new URL('../package.json', import.meta.url))).version));
  }, { changed: true }));

  test('outline and read: at most 100 paragraphs in the outline; pages that together are the whole, none twice', async () => {
    const lines = Array.from({ length: 130 }, (_, i) => `${i + 1} ${'y'.repeat(i === 60 ? 30_000 : 400 + i * 3)}`);
    await session(async ({ s, b, file }) => {
      const opened = await s.ok('open', { file });
      assert.deepEqual([opened.paragraphs, opened.outline.length, opened.outline[99].starts], [130, 100, lines[99].slice(0, 60)]);
      assert.match(opened.note, /stops at 100/);
      const whole = at(b, () => bo.read(bo.open(file, { actor: 't' })));
      const chars = (ps) => ps.reduce((n, p) => n + p.text.length, 0);
      for (const [start, to] of [[1, undefined], [55, 70], [130, 500]]) {
        const got = [];
        let from = start;
        do {
          const page = await s.ok('read', { file, from, to });
          assert.equal(page.total, 130);
          assert.ok(page.paragraphs.length === 1 || chars(page.paragraphs) <= 12_000, `a page of ${chars(page.paragraphs)} characters`);
          if (page.next) assert.ok(chars(page.paragraphs) + lines[page.next - 1].length > 12_000, 'the page could have held one more');
          got.push(...page.paragraphs);
          from = page.next;
        } while (from);
        assert.deepEqual(got, whole.slice(start - 1, to), `${start}..${to}`);
      }
      assert.deepEqual(await s.ok('read', { file, from: 131 }), { total: 130, paragraphs: [] });
      await s.no('read', { file, from: 5, to: 4 }, /not before/);
    }, { buf: docx(...lines), open: false });
  });

  test('history comes in pages that together are the whole log, for the document and for one chunk', () => session(async ({ s, b, file, ids }) => {
    for (let i = 0; i < 6; i += 1) await s.ok('edit', { file, edits: [replace(ids[i % 2], `${i} ${'h'.repeat(i === 3 ? 20_000 : 2500)}`)] });
    await s.ok('cite', { file, chunk: ids[1], quote: 'h'.repeat(100) });
    const size = (e) => e.changes.reduce((n, c) => n + (c.before_text?.length ?? 0) + (c.after_text?.length ?? 0), e.quote?.length ?? 0);
    for (const chunk of [undefined, ids[0]]) {
      const whole = at(b, () => bo.history(file, chunk));
      const got = [];
      let from;
      let pages = 0;
      do {
        const page = await s.ok('history', { file, chunk, from });
        assert.equal(page.total, whole.length);
        assert.ok(page.events.length === 1 || page.events.reduce((n, e) => n + size(e), 0) <= 12_000, 'a page too long');
        got.push(...page.events);
        from = page.next;
        pages += 1;
      } while (from);
      assert.ok(pages > 1);
      const page0 = await s.ok('history', { file, chunk });
      assert.deepEqual(page0.counts, tally(chunk ? { edits: 3 } : { edits: 6, opens: 1, quotes: 1 }));
      assert.deepEqual(got, JSON.parse(JSON.stringify(whole)), String(chunk));
      assert.deepEqual(await s.ok('history', { file, chunk, from: whole.length + 1 }), { total: whole.length, counts: page0.counts, events: [] });
    }
  }, { changed: true }));

  test('--folder: inside is served; outside, a look-alike beside it and a link out of it are refused', async () => {
    const b = box();
    const folder = path.join(path.dirname(b.file), 'allowed');
    const beside = `${folder}-not`;
    for (const d of [folder, beside]) { fs.mkdirSync(d); fs.copyFileSync(b.file, path.join(d, 'in.docx')); }
    fs.symlinkSync(beside, path.join(folder, 'out'), 'junction');
    fs.symlinkSync(folder, path.join(beside, 'back'), 'junction');
    const s = await server(b, { args: ['--actor', 'hostile', '--folder', folder] }).start();
    const inside = path.join(folder, 'in.docx');
    await s.open(inside);
    await s.ok('verify', { file: inside });
    await s.ok('open', { file: path.join(beside, 'back', 'in.docx') }); // resolves inside
    const before = at(b, () => snap(inside));
    for (const file of [b.file, path.join(beside, 'in.docx'), path.join(folder, 'out', 'in.docx'), path.join(folder, '..', 'doc.docx'), path.join(folder, 'out', 'new.docx')]) {
      for (const [name, a] of [['open', {}], ['read', {}], ['find', { text: 'a' }], ['edit', { edits: [replace('x', 'y')] }], ['cite', { chunk: 'x', quote: 'a' }], ['verify', {}], ['history', {}]]) {
        const why = await s.no(name, { file, ...a }, /outside the folder this server may use/);
        assert.ok(why.endsWith(folder), why);
      }
    }
    assert.deepEqual(at(b, () => snap(inside)), before, 'a refusal wrote something');
    await s.no('open', { file: folder }, /not a regular file/); // the folder itself passes the folder check
    assert.equal(await s.stop(), 0);
  });

  test('start-up refusals: exit 2, a reason on stderr, nothing on stdout', async () => {
    const b = box();
    const cases = [
      [[], /actor/], [['--actor'], /actor/], [['--actor', ''], /actor/], [['--actor', 'unknown'], /actor/], [['--actor', 'a\nb'], /actor/],
      [['--actor', 'a', '--actor', 'b'], /more than once/], [['--actor', 'a', '--folder', b.dir, '--folder', b.dir], /more than once/],
      [['--actor', 'a', '--bogus'], /bogus/], [['--actor', 'a', 'extra'], /extra/],
      [['--actor', 'a', '--folder'], /folder/], [['--actor', '--folder', b.dir], /actor/],
      [['--actor', 'a', '--folder', path.join(b.dir, 'nope')], /ENOENT/], [['--actor', 'a', '--folder', b.file], /not a directory/],
      [['--actor', 'a', '--folder', 'here'], /must be absolute/], [['--actor', 'a', '--folder', ''], /empty/],
    ];
    await Promise.all(cases.map(([args, why]) => new Promise((done, failed) => {
      execFile(process.execPath, [SERVER, ...args], { env: { ...process.env, BAREOFFICE_HOME: b.home }, timeout: 60_000 }, (e, stdout, stderr) => {
        try {
          assert.deepEqual([e?.code, stdout], [2, ''], `${JSON.stringify(args)}: ${stderr}`);
          assert.match(stderr, why);
          assert.match(stderr, /usage:/);
          done(undefined);
        } catch (x) { failed(x); }
      });
    })));
    assert.equal(fs.existsSync(b.home), false, 'a refused start wrote something');
  });

  test('closing stdin ends the process', () => session(async () => {}));

  test('SIGTERM and SIGINT end the process cleanly', { skip: process.platform === 'win32' && 'Windows has no signals to catch' }, async () => {
    for (const signal of ['SIGTERM', 'SIGINT']) {
      const s = await server(box()).start();
      s.child.kill(signal);
      assert.equal(await s.exited, 0, signal);
    }
  });

  test('a SIGTERM during a list of edits lets the list finish and be answered', { skip: process.platform === 'win32' && 'Windows has no signals to catch' }, async () => {
    const b = box();
    const s = await server(b, { preload: hook(`const rename = fs.renameSync;
fs.renameSync = (a, z) => { if (z === process.env.TARGET) process.kill(process.pid, 'SIGTERM'); return rename(a, z); };`), env: { TARGET: b.file } }).start();
    const ids = await s.open(b.file);
    assert.equal((await s.ok('edit', { file: b.file, edits: ids.map((c, i) => replace(c, `new ${i}`)) })).written, 3);
    assert.equal(await s.exited, 0);
    assert.deepEqual(texts(b.file), ['new 0', 'new 1', 'new 2']);
    assert.deepEqual(verified(b), { ok: true, problems: [] });
  });

  const STOP = /^stopped after [\d.]+ seconds: nothing was written\. Try fewer edits in a call; if it is still stopped, this file is too slow to handle here$/;

  /**
   * Code for a preload: in a worker, `body` stands in for zlib's inflateRawSync (`real`, its arguments `a`), in src/zip.js too.
   * `wait(ms)` holds the thread in short steps, so that a worker ended meanwhile does end.
   */
  const UNZIP = (body) => `${HOLD}
import { createRequire, syncBuiltinESMExports } from 'node:module';
import { isMainThread, threadId } from 'node:worker_threads';
const zlib = createRequire(import.meta.url)('node:zlib');
const real = zlib.inflateRawSync;
const wait = (ms) => { for (const end = Date.now() + ms; Date.now() < end;) hold(50); };
if (!isMainThread) { zlib.inflateRawSync = (...a) => { ${body} }; syncBuiltinESMExports(); }`;

  test('a limit that passes during an unzip: refused only once the unzip has ended, no other is started, nothing written', async () => {
    const b = box();
    // The first unzip of the first worker is held for far longer than its limit of 2 s. All marks go to stderr, the
    // refusal's too (written by the main thread as it replies), so their order there is the order things happened in.
    const preload = hook(`${UNZIP(`fs.writeSync(2, 'unzip ' + threadId + '\\n');
  if (threadId !== 1 || held) return real(...a);
  held = true;
  wait(5000);
  const out = real(...a);
  fs.writeSync(2, 'unzipped\\n');
  return out;`)}
let held = false;
if (isMainThread) {
  const write = process.stdout.write.bind(process.stdout);
  process.stdout.write = (s, ...r) => { if (String(s).includes('stopped after')) fs.writeSync(2, 'refused\\n'); return write(s, ...r); };
}
${LIMITS(2000, 60_000)}`);
    const s = await server(b, { preload }).start();
    await s.no('open', { file: b.file }, STOP);
    await said(s, 'refused\n');
    const marks = () => s.stderr().match(/^(unzip 1|unzipped|refused)$/gm);
    assert.deepEqual(marks(), ['unzip 1', 'unzipped', 'refused'], 'refused in the middle of the unzip, or another one started');
    assert.equal(fs.existsSync(b.home), false, 'the stopped call wrote something');
    noLeftovers(b);
    assert.equal((await s.ok('open', { file: b.file })).paragraphs, 3);
    assert.deepEqual(marks(), ['unzip 1', 'unzipped', 'refused'], 'the stopped call went on to another unzip');
    assert.deepEqual(at(b, () => logLines(b.file)).map((l) => l.op), ['open']);
    assert.deepEqual(verified(b), { ok: true, problems: [] });
    noLeftovers(b);
    assert.equal(await s.stop(), 0);
  });

  test('a call that is writing and unzips when the limit passes ends with success', async () => {
    const b = box();
    // `open` unzips again with its ledger lock held. That unzip outlasts the limit; the append after it is held too, so
    // that a stop which came late, after the unzip, would still find the call unfinished.
    const preload = hook(`${UNZIP(`if (!locked || held) return real(...a);
  held = true;
  wait(4000);
  fs.writeSync(2, 'unzipped while locked\\n');
  return real(...a);`)}
let locked = false;
let held = false;
const write = fs.writeFileSync;
fs.writeFileSync = (f, ...a) => { if (String(f).endsWith('.jsonl.lock')) locked = true; return write(f, ...a); };
const append = fs.appendFileSync;
fs.appendFileSync = (f, ...a) => { if (held) wait(1000); return append(f, ...a); };
${LIMITS(2000, 60_000)}`);
    const s = await server(b, { preload }).start();
    assert.equal((await s.ok('open', { file: b.file })).paragraphs, 3);
    await said(s, 'unzipped while locked'); // stderr is another pipe: it may come in after the answer
    assert.deepEqual(at(b, () => logLines(b.file)).map((l) => l.op), ['open']);
    assert.deepEqual(verified(b), { ok: true, problems: [] });
    noLeftovers(b);
    assert.equal(await s.stop(), 0);
  });

  test('a slow file is refused after 10 seconds, ping answers meanwhile, and nothing was made for it', async () => {
    const b = box(docx(...LINES), 'slow.docx');
    const s = await server(b, { preload: hook(SLOW) }).start();
    const order = [];
    const note = (name, p) => p.then((r) => { order.push(name); return r; });
    const t = Date.now();
    const slow = note('slow', s.no('open', { file: b.file }, STOP));
    await said(s, 'reading'); // the worker is in the call
    await Promise.all([
      note('ping', s.send('ping')), note('list', s.send('tools/list')), note('arguments', s.no('open', { file: 7 }, /must be a string/)),
    ]);
    assert.match(await slow, /^stopped after 10 seconds/);
    assert.ok(Date.now() - t >= 10_000);
    assert.deepEqual(order, ['ping', 'list', 'arguments', 'slow']);
    assert.equal(fs.existsSync(b.home), false, 'a stopped first open wrote something');
    assert.equal(await s.stop(), 0);
  });

  test('calls behind a slow one keep their order, each with its whole limit, and files open before are still open', async () => {
    const b = box();
    const slow = beside(b, 'slow.docx', docx(...LINES));
    // the queued calls have less than the slow one takes: a limit counted from queueing would stop them
    const s = await server(b, { preload: hook(`${SLOW}\n${LIMITS(60_000, 3000, 2500)}`) }).start();
    const ids = await s.open(b.file);
    const order = [];
    const note = (name, p) => p.then((r) => { order.push(name); return r; });
    const [a, edit, read] = await Promise.all([
      note('slow', s.call('open', { file: slow })),
      note('edit', s.call('edit', { file: b.file, edits: [replace(ids[1], 'after the stop.')] })),
      note('read', s.call('read', { file: b.file })),
      note('ping', s.send('ping')),
    ]);
    assert.match(a.text, STOP);
    assert.match(a.text, /^stopped after 3 seconds/);
    assert.equal(edit.error, false, edit.text);
    assert.deepEqual(read.data.paragraphs.map((p) => p.text), [LINES[0], 'after the stop.', LINES[2]]);
    assert.deepEqual(order, ['ping', 'slow', 'edit', 'read']);
    await s.no('read', { file: slow }, /not open/);
    assert.deepEqual(verified(b), { ok: true, problems: [] });
    assert.equal(await s.stop(), 0);
  });

  test('a list written only in part leaves the handle as far as it got, and it is still so after a stop', async () => {
    const b = box();
    const slow = beside(b, 'slow.docx', docx(...LINES));
    // the third line of the log cannot be appended: the second edit of the list, before anything of it is written
    const preload = hook(`${SLOW}
const append = fs.appendFileSync;
let n = 0;
fs.appendFileSync = (f, ...a) => { if (String(f).endsWith('.jsonl') && (n += 1) === 3) throw new Error('disk full'); return append(f, ...a); };
${LIMITS(60000, 60000, 500, 60000)}`);
    const s = await server(b, { preload }).start();
    const ids = await s.open(b.file);
    await s.no('edit', { file: b.file, edits: [replace(ids[0], 'first.'), replace(ids[1], 'second.')] }, /^1 of 2 edits were written, the rest were not: disk full$/);
    await s.no('open', { file: slow }, STOP);
    await s.ok('edit', { file: b.file, edits: [replace(ids[2], 'third.')] }); // the handle moved on with the first edit
    assert.deepEqual((await s.ok('read', { file: b.file })).paragraphs.map((p) => p.text), ['first.', LINES[1], 'third.']);
    assert.deepEqual(verified(b), { ok: true, problems: [] });
    assert.equal(await s.stop(), 0);
  });

  test('a call that is writing when the limit passes ends with success', async () => {
    const b = box();
    const preload = hook(`${HOLD}
const rename = fs.renameSync;
fs.renameSync = (a, z) => { if (z === process.env.TARGET) hold(5000); return rename(a, z); };
const ms = [60000, 3000, 60000];
Object.defineProperty(globalThis, 'bareofficeTestLimitMs', { get: () => (ms.length > 1 ? ms.shift() : ms[0]) });`);
    const s = await server(b, { preload, env: { TARGET: b.file } }).start();
    const ids = await s.open(b.file);
    // arguments too deep to hand to the worker: that call is answered, and must leave nothing behind that acts on the next
    const deep = `${'['.repeat(100_000)}${']'.repeat(100_000)}`;
    await s.raw(`{"jsonrpc":"2.0","id":"deep","method":"tools/call","params":{"name":"checkCite","arguments":{"citation":{"a":${deep}}}}}`, 'deep');
    const t = Date.now();
    const edit = s.ok('edit', { file: b.file, edits: [replace(ids[0], 'held.'), replace(ids[1], 'held too.')] });
    assert.deepEqual((await s.send('ping')).result, {});
    assert.equal((await edit).written, 2);
    assert.ok(Date.now() - t >= 5000, 'the call was not held past its limit');
    assert.deepEqual((await s.ok('read', { file: b.file })).paragraphs.map((p) => p.text), ['held.', 'held too.', LINES[2]]);
    assert.deepEqual(texts(b.file), ['held.', 'held too.', LINES[2]]);
    assert.deepEqual(verified(b), { ok: true, problems: [] });
    noLeftovers(b);
    assert.equal(await s.stop(), 0);
  });

  test('a new store whose key is being made when the limit passes, the input already ended: finished and whole', async () => {
    const b = box();
    const preload = hook(`${HOLD}
const write = fs.writeFileSync;
fs.writeFileSync = (f, ...a) => { write(f, ...a); if (String(f).replace(/\\\\/g, '/').endsWith('/store/key')) hold(4500); };
globalThis.bareofficeTestLimitMs = 3000;`);
    const s = await server(b, { preload }).start();
    const t = Date.now();
    const open = s.ok('open', { file: b.file });
    const code = s.stop();
    assert.equal((await open).paragraphs, 3);
    assert.equal(await code, 0);
    assert.ok(Date.now() - t >= 4500, 'the call was not held');
    assert.deepEqual(filesUnder(b.home).filter((f) => !f.endsWith('.jsonl')), ['key', 'key.pub']);
    assert.deepEqual(verified(b), { ok: true, problems: [] });
    noLeftovers(b);
  });

  /** worker.js run by itself on the store of `b`, a call's flag set by hand. */
  function direct(b, { env = {}, ...options } = {}) {
    const w = new Worker(new URL('../src/mcp/worker.js', import.meta.url), { workerData: { config: { actor: 'a' }, docs: new Map() }, env: { ...process.env, BAREOFFICE_HOME: b.home, ...env }, ...options });
    const call = (name, args, state) => {
      const flag = new Int32Array(new SharedArrayBuffer(4));
      flag[0] = state;
      return new Promise((done) => {
        const onMessage = (m) => { if (!m.started) { w.off('message', onMessage); done({ ...m, flag: flag[0] }); } };
        w.on('message', onMessage);
        w.postMessage({ name, args, flag });
      });
    };
    return { call, end: () => w.terminate() };
  }
  /** The lines in a docx whose one entry is stored, not compressed: reading it takes no unzip. */
  function stored() {
    const data = Buffer.from(bodyXml(LINES.map(P).join('')));
    const buf = patchCentral(makeZip([{ name: 'word/document.xml', data, rawComp: data }]), 'word/document.xml', 10, (out, i) => out.writeUInt16LE(0, i));
    buf.writeUInt16LE(0, 8); // the method in the local header of that one entry
    return buf;
  }

  test('the worker writes nothing for a call the server has stopped: not the store, the key, a lock or the file', async () => {
    // stored: a stopped call starts no unzip, so on a compressed file none of these would get as far as the write gate
    const b = box(stored());
    const { call, end } = direct(b);
    try {
      const first = await call('open', { file: b.file }, STOPPED);
      assert.deepEqual([first.answer.isError, first.flag, first.docs], [true, STOPPED, []]);
      assert.equal(fs.existsSync(b.home), false);
      const opened = await call('open', { file: b.file }, FREE);
      assert.deepEqual([opened.answer.isError, opened.flag], [false, WRITING], 'the key lock and the ledger lock, one call');
      const ids = JSON.parse(opened.answer.content[0].text).outline.map((o) => o.chunk);
      const before = at(b, () => snap(b.file));
      for (const [name, args] of [['open', {}], ['edit', { edits: [replace(ids[0], 'x')] }], ['cite', { chunk: ids[0], quote: 'Alpha' }]]) {
        assert.equal((await call(name, { file: b.file, ...args }, STOPPED)).answer.isError, true, name);
        assert.deepEqual(at(b, () => snap(b.file)), before, name);
      }
      assert.equal((await call('read', { file: b.file }, STOPPED)).answer.isError, false, 'a read writes nothing');
    } finally { await end(); }
  });

  test('a stopped call on a compressed file starts no unzip', async () => {
    const b = box();
    const unzips = path.join(tmp(), 'unzips');
    const count = () => fs.readFileSync(unzips, 'utf8').length;
    const preload = hook(UNZIP(`fs.appendFileSync(process.env.UNZIPS, 'u'); return real(...a);`));
    const { call, end } = direct(b, { env: { UNZIPS: unzips }, execArgv: ['--import', preload] });
    try {
      assert.equal((await call('open', { file: b.file }, FREE)).answer.isError, false);
      const before = count(); // throws if the preload is not in the worker
      const read = await call('read', { file: b.file }, STOPPED);
      assert.deepEqual([read.answer.isError, read.answer.content[0].text], [true, 'the call was stopped: nothing is written']);
      assert.equal(count(), before);
    } finally { await end(); }
  });

  test('stops at many moments: what was answered as written is there, what was refused is not, every log verifies', async (t) => {
    const lines = Array.from({ length: 300 }, (_, i) => `${i} some words of a paragraph.`);
    const count = { open: [0, 0], edit: [0, 0], cite: [0, 0] }; // [done, stopped]
    let calls = 0;
    await Promise.all(Array.from({ length: 4 }, async (_, k) => {
      const b = box(docx(...lines));
      // every call its own limit, from 1 ms on; one in six is long enough for anything, so that files do get opened
      const preload = hook(`Object.defineProperty(globalThis, 'bareofficeTestLimitMs', { get: () => (Math.random() < 1 / 6 ? 60000 : 1 + Math.floor(Math.random() ** 2 * 100)) });`);
      const s = await server(b, { preload }).start();
      const files = [b.file, beside(b, 'second.docx', docx(...lines))].map((file) => ({ file, ids: null, ops: [], written: [], refused: [] }));
      for (let i = 0; i < 40; i += 1) {
        const f = files[Math.floor(Math.random() * 2)];
        const kind = !f.ids || Math.random() < 0.1 ? 'open' : Math.random() < 0.7 ? 'edit' : 'cite';
        const marks = [0, 1, 2].map((n) => `mark ${k}.${i}.${n}.`);
        const at0 = f.ids?.[Math.floor(Math.random() * f.ids.length)];
        const r = await s.call(kind, {
          file: f.file,
          ...(kind === 'edit' ? { edits: marks.map((text) => ({ op: 'insertAfter', chunk: at0, text })) } : {}),
          ...(kind === 'cite' ? { chunk: at0, quote: ' ' } : {}),
        });
        calls += 1;
        assert.ok(r.died === undefined && !r.rpc, JSON.stringify(r).slice(0, 300));
        if (r.error) assert.match(r.text, STOP);
        count[kind][r.error ? 1 : 0] += 1;
        if (kind === 'edit') (r.error ? f.refused : f.written).push(...marks);
        if (!r.error) f.ops.push(...(kind === 'edit' ? marks.map(() => 'insertAfter') : [kind]));
        if (!r.error && kind === 'open') f.ids = r.data.outline.map((o) => o.chunk);
      }
      assert.equal(await s.stop(), 0);
      noLeftovers(b);
      for (const f of files) {
        const here = { ...b, file: f.file };
        const logged = at(here, () => fs.existsSync(logPath(f.file)));
        assert.equal(logged, f.ops.length > 0, 'a ledger for a file never opened, or none for one that was');
        if (logged) {
          assert.deepEqual(verified(here), { ok: true, problems: [] });
          assert.deepEqual(at(here, () => logLines(f.file)).map((l) => l.op), f.ops);
        }
        const now = new Set(texts(f.file));
        const ledger = logged ? at(here, () => fs.readFileSync(logPath(f.file), 'utf8')) : '';
        for (const m of f.written) assert.ok(now.has(m) && ledger.includes(m), `written, not there: ${m}`);
        for (const m of f.refused) assert.ok(!now.has(m) && !ledger.includes(m), `refused, yet there: ${m}`);
        assert.equal(now.size, lines.length + f.written.length);
      }
    }));
    t.diagnostic(`${calls} calls, [done, stopped]: ${JSON.stringify(count)}`);
    assert.ok(calls >= 100);
    for (const [kind, [done]] of Object.entries(count)) assert.ok(done, `${kind}: none done`);
    // only edit is asked to have been stopped: open and cite may never be by luck (cite takes the write lock at once, D40;
    // Windows timers fire no sooner than about 15 ms). Their stop is tested in 'the worker writes nothing for a call ...'
    assert.ok(count.edit[1], 'edit: none stopped');
  });

  test('a worker that dies: -32603, a new one with the same handles; one that died writing leaves a handle to open again', async () => {
    const b = box();
    const other = beside(b, 'other.docx', docx(...LINES));
    const oom = beside(b, 'oom.docx', docx(...LINES));
    // in the worker only: one that runs out of memory, one that ends in the middle of a write; and printing, which is not protocol
    const preload = hook(`import { isMainThread } from 'node:worker_threads';
if (!isMainThread) {
  console.log('printed by a worker');
  process.stdout.write('written by a worker\\n');
  const read = fs.readFileSync;
  fs.readFileSync = (f, ...a) => { if (String(f).endsWith('oom.docx')) for (const all = [];;) all.push([1, 2, 3, 4, 5, 6, 7, 8]); return read(f, ...a); };
  const rename = fs.renameSync;
  fs.renameSync = (a, z) => { rename(a, z); if (z === process.env.TARGET) process.exit(7); };
} else globalThis.bareofficeTestLimitMs = 120_000; // filling the heap can take over 10 s on a busy machine`);
    // a small heap, the workers' too, so that running out of it is quick. It is filled with small arrays: with large ones,
    // Node 24 now and then aborts the whole process ("Reached heap limit") where it should end the worker
    const s = await server(b, { preload, env: { TARGET: b.file, NODE_OPTIONS: '--max-old-space-size=64' } }).start();
    const ids = await s.open(b.file);
    const theirs = await s.open(other);
    const r = await s.call('open', { file: oom });
    assert.deepEqual([r.rpc, r.text], [-32603, 'internal error']);
    await s.ok('edit', { file: other, edits: [replace(theirs[0], 'still open.')] });
    const q = await s.call('edit', { file: b.file, edits: [replace(ids[0], 'written, then dead.')] });
    assert.deepEqual([q.rpc, q.text], [-32603, 'internal error']);
    await s.ok('edit', { file: other, edits: [replace(theirs[1], 'still open too.')] });
    await s.no('edit', { file: b.file, edits: [replace(ids[1], 'x')] }, /^file changed since open: open it again$/);
    await s.open(b.file);
    assert.deepEqual(await s.ok('verify', { file: b.file }), { ok: true, problems: [] });
    noLeftovers(b);
    assert.equal(await s.stop(), 0);
    assert.match(s.stderr(), /ERR_WORKER_OUT_OF_MEMORY/);
    assert.match(s.stderr(), /printed by a worker\n/);
    assert.match(s.stderr(), /written by a worker\n/);
  });

  test('the input ends during a slow call: it and the calls behind it are answered, then the server ends', async () => {
    const b = box();
    const slow = beside(b, 'slow.docx', docx(...LINES));
    const s = await server(b, { preload: hook(`${SLOW}\n${LIMITS(2000, 60_000)}`) }).start();
    const first = s.no('open', { file: slow }, STOP);
    const second = s.ok('open', { file: b.file });
    const code = s.stop();
    await first;
    assert.equal((await second).paragraphs, 3);
    assert.equal(await code, 0);
  });

  test('SIGTERM during a slow call: it is answered at the limit, a queued one is not run, then the server ends', posix, async () => {
    const b = box();
    const slow = beside(b, 'slow.docx', docx(...LINES));
    // long enough for the signal to arrive before the limit does, on a busy machine too
    const s = await server(b, { preload: hook(`${SLOW}\nglobalThis.bareofficeTestLimitMs = 8000;`) }).start();
    const first = s.no('open', { file: slow }, STOP);
    const second = s.no('open', { file: b.file }, /^not run: the server is stopping\. Nothing was written$/);
    await said(s, 'reading');
    s.child.kill('SIGTERM');
    await Promise.all([first, second]);
    assert.equal(await s.exited, 0);
    assert.equal(fs.existsSync(b.home), false);
  });

  test('another program writes the file right after the edit: the edit is still reported as written', async () => {
    const theirs = docx('written by another program');
    const other = path.join(tmp(), 'theirs.docx');
    fs.writeFileSync(other, theirs);
    const b = box();
    const s = await server(b, { preload: hook(`const rename = fs.renameSync;
fs.renameSync = (a, z) => { rename(a, z); if (z === process.env.TARGET) fs.copyFileSync(process.env.THEIRS, z); };`), env: { TARGET: b.file, THEIRS: other } }).start();
    const ids = await s.open(b.file);
    const r = await s.ok('edit', { file: b.file, edits: [replace(ids[0], 'mine.')] });
    assert.deepEqual([r.written, r.changed], [1, [{ chunk: ids[0], addr: 'p:1', starts: 'mine.' }]]);
    assert.deepEqual(fs.readFileSync(b.file), theirs);
    await s.no('edit', { file: b.file, edits: [replace(ids[1], 'x')] }, /file changed since open/);
    assert.equal(await s.stop(), 0);
  });

  test('a bug is a protocol error, not a refusal, and the server goes on', async () => {
    // two faults planted in the server: one in verify, one inside the check of a single edit of a list
    const preload = hook(`const exists = fs.existsSync;
fs.existsSync = (f) => { if (String(f).endsWith('.jsonl') && process.env.ARMED) throw new TypeError('planted'); return exists(f); };
const find = Array.prototype.findIndex;
Array.prototype.findIndex = function (...a) { if (this[0]?.h) throw new TypeError('planted in the list'); return find.apply(this, a); };`);
    const b = box();
    const s = await server(b, { preload, env: { ARMED: '1' } }).start();
    const r = await s.call('verify', { file: b.file });
    assert.deepEqual([r.rpc, r.text], [-32603, 'internal error']);
    assert.deepEqual((await s.send('ping')).result, {});
    assert.equal(await s.stop(), 0);
    assert.match(s.stderr(), /internal error: TypeError: planted/); // read once the process is gone: all of stderr is in

    const c = box();
    const t = await server(c, { preload }).start();
    const ids = await t.open(c.file);
    const q = await t.call('edit', { file: c.file, edits: [replace(ids[0], 'x')] });
    assert.deepEqual([q.rpc, q.text], [-32603, 'internal error']);
    assert.equal(await t.stop(), 0);
    assert.match(t.stderr(), /planted in the list/);
    assert.deepEqual(texts(c.file), LINES);
  });

  test('two servers on one file: it holds exactly the edits reported as written, and the log agrees', async () => {
    const b = box();
    const s = [await server(b).start(), await server(b).start()];
    for (let r = 0; r < 10; r += 1) {
      await s[0].open(b.file);
      const ids = await s[1].open(b.file);
      const was = texts(b.file);
      const out = await Promise.all(s.map((x, k) => x.call('edit', { file: b.file, edits: [replace(ids[k], `server ${k} round ${r}.`)] })));
      for (const o of out) if (o.error) assert.match(o.text, /ledger is busy|ledger moved on|changed since open/);
      assert.deepEqual(texts(b.file), was.map((t, k) => (k < 2 && !out[k].error ? `server ${k} round ${r}.` : t)), `round ${r}`);
      assert.deepEqual(verified(b), { ok: true, problems: [] }, `round ${r}`);
    }
    for (const x of s) assert.equal(await x.stop(), 0);
  });

  /** After a kill: the file is whole, old or as logged; verify names a gap; a new server opens it and it verifies. */
  async function aftermath(b, was) {
    const last = at(b, () => logLines(b.file)).at(-1);
    const now = sha(fs.readFileSync(b.file));
    const gap = last.op === 'replace' && last.file_after !== `sha256:${now}`;
    for (const e of readZip(fs.readFileSync(b.file)).entries) entryData(e);
    assert.ok(soundTags(docXml(b.file)), 'broken XML');
    if (gap) assert.equal(now, was, 'the file is neither the old one nor the logged one');
    // a kill between making the lock and writing the pid in it leaves it empty: with no pid to ask about, it is refused
    // until it is old, so it is made old here rather than waited for (lock 4). A lock with a pid gets no such help
    const lock = at(b, () => `${logPath(b.file)}.lock`);
    if (fs.existsSync(lock) && fs.statSync(lock).size === 0) {
      assert.throws(() => verified(b), /ledger is busy/);
      const old = new Date(Date.now() - 60_000);
      fs.utimesSync(lock, old, old);
    }
    const v = verified(b);
    if (gap) assert.match(v.problems.join('; '), /changed outside bareoffice/);
    else assert.deepEqual(v.problems, []);
    const s = await server(b).start();
    await s.open(b.file);
    assert.deepEqual(await s.ok('verify', { file: b.file }), { ok: true, problems: [] });
    at(b, () => assert.ok(!fs.existsSync(`${b.file}.bareoffice.tmp`) && !fs.existsSync(`${logPath(b.file)}.lock`), 'a leftover file'));
    assert.equal(await s.stop(), 0);
    return gap;
  }

  test('killed between the ledger line and the file write: the next open heals it', async () => {
    const b = box();
    // the signal can take effect a little later, so the worker goes no further; bounded, so that it cannot hang
    const s = await server(b, { preload: hook(`${HOLD}
const rename = fs.renameSync;
fs.renameSync = (a, z) => {
  if (z === process.env.TARGET) { process.kill(process.pid, 'SIGKILL'); hold(30_000); throw new Error('the kill did not end the process'); }
  return rename(a, z);
};`), env: { TARGET: b.file } }).start();
    const ids = await s.open(b.file);
    const was = sha(fs.readFileSync(b.file));
    const r = await s.call('edit', { file: b.file, edits: [replace(ids[0], 'never lands.')] });
    assert.notEqual(r.died, undefined, 'the server was not killed');
    assert.equal(await aftermath(b, was), true, 'the kill did not land in the gap');
  });

  test('killed between making the lock and writing the pid in it: recovered once the empty lock is old', async () => {
    const b = box();
    // the ledger is there already only after the first open, so it is the edit that is killed
    const s = await server(b, { preload: hook(`${HOLD}
const write = fs.writeFileSync;
fs.writeFileSync = (f, ...a) => {
  if (String(f).endsWith('.jsonl.lock') && fs.existsSync(String(f).slice(0, -'.lock'.length))) {
    fs.openSync(f, 'wx'); process.kill(process.pid, 'SIGKILL'); hold(30_000); throw new Error('the kill did not end the process');
  }
  return write(f, ...a);
};`) }).start();
    const ids = await s.open(b.file);
    const was = sha(fs.readFileSync(b.file));
    const r = await s.call('edit', { file: b.file, edits: [replace(ids[0], 'never lands.')] });
    assert.notEqual(r.died, undefined, 'the server was not killed');
    at(b, () => {
      assert.equal(fs.readFileSync(`${logPath(b.file)}.lock`, 'utf8'), '', 'no empty lock was left');
      assert.equal(logLines(b.file).at(-1).op, 'open');
    });
    assert.equal(sha(fs.readFileSync(b.file)), was);
    assert.equal(await aftermath(b, was), false);
  });

  test('killed from outside at random moments during edits: every time recovered', async () => {
    for (let round = 0; round < 5; round += 1) {
      await Promise.all(Array.from({ length: 8 }, async (_, k) => {
        const b = box();
        const s = await server(b).start();
        const ids = await s.open(b.file);
        const was = sha(fs.readFileSync(b.file));
        const p = s.call('edit', { file: b.file, edits: [replace(ids[0], `try ${round} ${k}.`)] });
        setTimeout(() => s.child.kill('SIGKILL'), Math.random() * 15);
        await p;
        await s.exited;
        await aftermath(b, was);
      }));
    }
  });
});
