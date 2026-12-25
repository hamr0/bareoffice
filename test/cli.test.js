// The operator CLI (PRD 7.1 step 5, D35, D41), run as real processes. Every test has its own folder and store, so they all
// run at the same time; anything that reads a store from this process does it inside at().
import { describe, test } from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { createPublicKey, generateKeyPairSync, createHash } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import * as bo from '../src/index.js';
import { sandbox, tmp, miniDocx, logPath, filesUnder, sha, T } from './helpers.js';

const CLI = fileURLToPath(new URL('../src/cli.js', import.meta.url));
const SERVER = fileURLToPath(new URL('../src/mcp/server.js', import.meta.url));
const INDEX = new URL('../src/index.js', import.meta.url).href;
const ESC = '\u001b';
const { version: VERSION } = JSON.parse(fs.readFileSync(new URL('../package.json', import.meta.url), 'utf8'));
/** Anything that could drive a terminal or fake a line; the newline between our own lines is the one allowed. */
const RAW = /(?!\n)[\p{Cc}\p{Cf}\u2028\u2029]/u;

const P = (t) => `<w:p>${T(t)}</w:p>`;
const docx = (...lines) => miniDocx(lines.map(P).join(''));
const box = (buf = docx('Alpha line one.', 'Bravo line two.'), name = 'doc.docx') => sandbox(buf, name);
const at = (b, fn) => { process.env.BAREOFFICE_HOME = b.home; return fn(); };
/** A module for --import. */
function hook(code) {
  const f = path.join(tmp(), 'hook.mjs');
  fs.writeFileSync(f, `import fs from 'node:fs';\n${code}\n`);
  return pathToFileURL(f).href;
}
/** A preload under which `new Date()` is this moment: how a ledger gets another day, signed as always. */
const clock = (iso) => hook(`const Real = Date;
globalThis.Date = class extends Real { constructor(...a) { if (a.length) super(...a); else super(${JSON.stringify(iso)}); } };`);

/** Run node; `input` goes to stdin. */
function node(args, { b, cwd, env = {}, input } = {}) {
  const child = spawn(process.execPath, args, { cwd, env: { ...process.env, ...(b ? { BAREOFFICE_HOME: b.home } : {}), ...env } });
  let out = '';
  let err = '';
  child.stdout.setEncoding('utf8').on('data', (d) => { out += d; });
  child.stderr.setEncoding('utf8').on('data', (d) => { err += d; });
  child.stdin.on('error', () => {});
  child.stdin.end(input);
  return new Promise((done) => child.on('close', (code) => done({ code, out, err })));
}
/** The command line, with `preload` if given. */
const cli = (args, { preload, ...o } = {}) => node([...(preload ? ['--import', preload] : []), CLI, ...args], o);
/** Run library code on the document of `b` in a process of its own, at the moment `iso`. */
async function then(b, iso, actor, code) {
  const r = await node(['--import', clock(iso), '--input-type=module', '-e',
    `import { open, edit, cite } from '${INDEX}';
const file = ${JSON.stringify(b.file)}; const me = { actor: ${JSON.stringify(actor)} }; const doc = open(file, me); const id = doc.ids.map((x) => x.id);
${code}`], { b });
  assert.equal(r.code, 0, r.err);
}

/** A refusal: exit 2, nothing on stdout, the message and no stack. */
function assertRefused(r, re) {
  assert.equal(r.code, 2, r.err || r.out);
  assert.equal(r.out, '');
  assert.match(r.err, re);
  assert.doesNotMatch(r.err, /^\s+at /m, 'a refusal printed a stack');
}
/** A logged document with one edit. */
function logged(buf, name) {
  const b = box(buf, name);
  at(b, () => { const d = bo.open(b.file, { actor: 'a' }); bo.edit(d, { op: 'replace', chunk: d.ids[0].id, text: 'Alpha changed.' }, { actor: 'a' }); });
  return b;
}
const lines = (f) => fs.readFileSync(f, 'utf8').split('\n').filter(Boolean);
const put = (f, list) => fs.writeFileSync(f, `${list.join('\n')}\n`);
/** Change one line of a ledger, keeping it JSON. */
function tamper(ledger, n, fn) {
  const list = lines(ledger);
  const o = JSON.parse(list[n]);
  fn(o);
  list[n] = JSON.stringify(o);
  put(ledger, list);
}
/** An export of `b`, and the document copied somewhere else: what an auditor holds. */
async function audit(b) {
  const out = path.join(tmp(), 'export');
  const r = await cli(['export', b.file, out], { b });
  assert.equal(r.code, 0, r.err);
  const elsewhere = { home: path.join(tmp(), 'no-store') };
  const file = path.join(fs.realpathSync(tmp()), path.basename(b.file));
  fs.copyFileSync(b.file, file);
  return {
    out, file, elsewhere, exported: r.out, ledger: path.join(out, `${path.basename(file)}.jsonl`), key: path.join(out, 'key.pub'),
    check: () => cli(['verify', file, '--from', out], { b: elsewhere }),
  };
}
/** What is in a folder, byte for byte. */
const folderSnap = (d) => filesUnder(d).map((f) => [f, sha(fs.readFileSync(path.join(d, f)))]);
const fp = (pem) => `sha256:${createHash('sha256').update(createPublicKey(pem).export({ type: 'spki', format: 'der' })).digest('hex')}`;

describe('cli', { concurrency: true }, () => {
  test('the package installs it as the bareoffice command', () => {
    const pkg = JSON.parse(fs.readFileSync(new URL('../package.json', import.meta.url), 'utf8'));
    assert.deepEqual(pkg.bin, { bareoffice: 'src/cli.js' });
    assert.ok(fs.readFileSync(CLI, 'utf8').startsWith('#!/usr/bin/env node\n'));
    if (process.platform !== 'win32') assert.ok(fs.statSync(CLI).mode & 0o111, 'not executable');
  });

  test('a command line that cannot be run: usage on stderr, exit 2; --help: stdout, exit 0', async () => {
    const b = logged();
    const bad = [[], ['edit', b.file], ['constructor'], ['verify'], ['verify', b.file, b.file], ['verify', b.file, '--from'],
      ['verify', b.file, '--from', 'a', '--from', 'b'], ['verify', b.file, '--quiet'], ['history'], ['history', b.file, '--from', 'x'], ['export', b.file], ['export', b.file, 'a', 'b']];
    for (const args of bad) assertRefused(await cli(args, { b }), /usage:\n {2}bareoffice mcp/);
    for (const args of [['--help'], ['verify', '--help']]) {
      const r = await cli(args, { b });
      assert.deepEqual([r.code, r.err], [0, '']);
      assert.match(r.out, /^usage:\n/);
    }
  });

  test('verify: ok is 0; a changed file, a changed log line and a missing log are 1; relative paths work', async () => {
    const b = logged();
    const cwd = path.dirname(b.file);
    const good = await cli(['verify', 'doc.docx'], { b, cwd });
    assert.deepEqual(good, { code: 0, out: `${b.file}: ok\n`, err: '' });

    const changed = logged();
    fs.writeFileSync(changed.file, docx('Rewritten outside.'));
    const r1 = await cli(['verify', changed.file], { b: changed });
    assert.equal(r1.code, 1);
    assert.match(r1.out, /: \d+ problems\n[\s\S]*changed outside bareoffice/);

    const line = logged();
    at(line, () => tamper(logPath(line.file), 1, (o) => { o.signed.actor = 'someone else'; }));
    const r2 = await cli(['verify', line.file], { b: line });
    assert.equal(r2.code, 1);
    assert.match(r2.out, /: 1 problem\n {2}line 2: bad signature\n/);

    const none = box();
    const r3 = await cli(['verify', none.file], { b: none });
    assert.deepEqual([r3.code, r3.out], [1, `${none.file}: 1 problem\n  no log for this file\n`]);
    assert.ok(!fs.existsSync(none.home), 'verify made a store');
  });

  test('verify: blanked texts are listed and are not a problem', async () => {
    const b = logged();
    at(b, () => tamper(logPath(b.file), 1, (o) => { for (const k of Object.keys(o.text)) o.text[k] = ''; }));
    const r = await cli(['verify', b.file], { b });
    assert.equal(r.code, 0, r.out);
    assert.match(r.out, /: ok\n {2}blanked text, not a problem: line 2, sha256:[0-9a-f]{64}\n/);
    const h = await cli(['history', b.file], { b });
    assert.deepEqual([h.code, h.err], [0, '']);
    assert.match(h.out, /p:1 after: {2}\(redacted\)\n/);
  });

  test('refused paths are 2: inside the store, "~", empty', async () => {
    const b = logged();
    for (const command of ['verify', 'history']) {
      assertRefused(await cli([command, path.join(b.home, 'x.docx')], { b }), /inside the bareoffice store/);
      assertRefused(await cli([command, '~/x.docx'], { b }), /must not use "~"/);
      assertRefused(await cli([command, ''], { b }), /empty string/);
    }
    assertRefused(await cli(['verify', b.file, '--from', b.home], { b }), /inside the bareoffice store/);
  });

  test('a fault in the code is shown as one, with where it happened', async () => {
    const b = logged();
    const preload = hook(`const real = fs.existsSync; fs.existsSync = (f) => { if (String(f).endsWith('.jsonl')) throw new TypeError('planted'); return real(f); };`);
    const r = await cli(['verify', b.file], { b, preload });
    assert.equal(r.code, 2);
    assert.match(r.err, /^TypeError: planted\n\s+at /);
  });

  test('history: every event with its words, and the counts per UTC day and actor, whatever the local zone', async () => {
    const b = box();
    await then(b, '2026-12-23T23:59:58.000Z', 'ann', `edit(doc, { op: 'replace', chunk: id[0], text: 'Alpha changed.' }, me);
edit(doc, { op: 'insertBefore', chunk: id[1], text: 'Put before.' }, me); cite(doc, id[0], 'changed', me);`);
    await then(b, '2026-12-23T23:59:59.000Z', 'bob', `edit(doc, { op: 'insertAfter', chunk: id[0], text: 'Put after.' }, me);`);
    fs.writeFileSync(b.file, docx('Typed in Word.', 'And another.', 'And a third.'));
    await then(b, '2026-12-24T00:00:01.000Z', 'bob', `edit(doc, { op: 'delete', chunk: id[2] }, me); cite(doc, id[0], 'Word', me); cite(doc, id[0], 'Typed', me);`);
    await then(b, '2026-12-24T00:00:02.000Z', 'ann', '');

    const counts = `
2026-12-23  ann: 2 edits, 1 open, 1 quote
2026-12-23  bob: 1 edit, 1 open
2026-12-24  unknown: 1 outside change
2026-12-24  bob: 1 edit, 1 open, 2 quotes
2026-12-24  ann: 1 open
`;
    let out;
    for (const TZ of ['Pacific/Kiritimati', 'Pacific/Pago_Pago']) {
      const r = await cli(['history', b.file], { b, env: { TZ } });
      assert.deepEqual([r.code, r.err], [0, '']);
      assert.ok(r.out.endsWith(counts), r.out);
      out = r.out;
    }
    assert.ok(out.startsWith(`0  2026-12-23T23:59:58.000Z  ann  open  bareoffice ${VERSION}
1  2026-12-23T23:59:58.000Z  ann  replace
     p:1 before: Alpha line one.
     p:1 after:  Alpha changed.
2  2026-12-23T23:59:58.000Z  ann  insertBefore
     p:2 after:  Put before.
3  2026-12-23T23:59:58.000Z  ann  cite
     p:1 quote: changed
`), out);
    assert.match(out, /\d {2}2026-12-24T00:00:01\.000Z {2}unknown {2}outside\n( {5}p:\d+ (before|after): .*\n){2,}/);
    assert.match(out, /bob {2}delete\n {5}p:3 before: And a third\.\n/);
  });

  test('history: a move shows both places and counts as an edit; an open line with no version prints none', async () => {
    const b = logged();
    at(b, () => { const d = bo.open(b.file, { actor: 'a' }); bo.edit(d, { op: 'moveAfter', chunk: d.ids[0].id, anchor: d.ids[1].id }, { actor: 'a' }); });
    const r = await cli(['history', b.file], { b });
    assert.deepEqual([r.code, r.err], [0, '']);
    assert.match(r.out, / a {2}moveAfter\n {5}p:1 before: Alpha changed\.\n {5}p:2 after: {2}Alpha changed\.\n/);
    assert.match(r.out, /a: 2 edits, 2 opens\n$/);
    assert.equal(r.out.match(new RegExp(` a {2}open {2}bareoffice ${VERSION.replaceAll('.', '\\.')}\n`, 'g')).length, 2);
    at(b, () => tamper(logPath(b.file), 0, (o) => { delete o.signed.version; }));
    assert.match((await cli(['history', b.file], { b })).out, /^0 {2}\S+ {2}a {2}open\n/);
  });

  test('history does not hide a problem verify finds: it lists the log, warns on stderr and exits 0; with no log it is 2', async () => {
    const b = logged();
    at(b, () => tamper(logPath(b.file), 1, (o) => { o.signed.actor = 'someone else'; }));
    const r = await cli(['history', b.file], { b });
    assert.equal(r.code, 0);
    assert.match(r.out, /someone else {2}replace/);
    const warning = 'WARNING: verify finds a problem, so the list above may be incomplete or wrong:';
    assert.ok(r.err.startsWith(`\n${warning}\n  line 2: bad signature\n`), r.err);
    // the log is whole and only the document has moved on, as after an edit in Word
    const word = logged();
    fs.writeFileSync(word.file, docx('Edited in Word.'));
    const w = await cli(['history', word.file], { b: word });
    assert.equal(w.code, 0);
    assert.ok(w.err.startsWith(`\n${warning}\n  file on disk differs`), w.err);
    const none = box();
    assertRefused(await cli(['history', none.file], { b: none }), /^no log for this file\n$/);
  });

  test('history of a log it cannot read: exit 2, what verify finds, no stack; a bug stays a bug', async () => {
    const cases = { '{}': /\n {2}line 2: malformed /, 'null': /\n {2}line 2: malformed /, '{"signed":{"changes":[null]},"sig":"x"}': /\n {2}line 2: malformed /, 'not json': /\n {2}line 2: not valid JSON\n/ };
    for (const [line, found] of Object.entries(cases)) {
      const b = logged();
      at(b, () => { const list = lines(logPath(b.file)); list[1] = line; put(logPath(b.file), list); });
      const r = await cli(['history', b.file], { b });
      assertRefused(r, /^the log cannot be read\. verify finds:\n/);
      assert.match(r.err, found);
    }
    // history() fails once while the log is sound: that is not the log's fault, and is not passed off as it
    const preload = hook(`const there = fs.existsSync; let once = true;
fs.existsSync = (f) => { if (once && String(f).endsWith('.jsonl')) { once = false; throw new TypeError('planted'); } return there(f); };`);
    const b = logged();
    const r = await cli(['history', b.file], { b, preload });
    assert.equal(r.code, 2);
    assert.match(r.err, /^TypeError: planted\n\s+at /);
  });

  test('nothing from a document, a log or a path reaches the terminal raw', async () => {
    const nasty = `evil${ESC}[2J\u009b\u202e\u2028\u200b`;
    const code = `evil\\u{1b}[2J\\u{9b}\\u{202e}\\u{2028}\\u{200b}`;
    const b = box(miniDocx(`<w:p><w:r><w:t>one</w:t><w:tab/><w:t>two</w:t><w:br/><w:t>9  fake  line</w:t></w:r></w:p>`));
    at(b, () => {
      const me = { actor: `x\u009b\u2028\u202ey` }; // the library takes these in a name
      const d = bo.open(b.file, me);
      bo.cite(d, d.ids[0].id, 'two\n9', me);
      bo.edit(d, { op: 'insertAfter', chunk: d.ids[0].id, text: `a\u009b31mred\u2029end` }, me);
    });
    const h = await cli(['history', b.file], { b });
    assert.equal(h.code, 0, h.err);
    assert.doesNotMatch(h.out + h.err, RAW);
    assert.ok(h.out.includes('quote: two\\u{a}9\n'), h.out);
    assert.ok(h.out.includes('after:  a\\u{9b}31mred\\u{2029}end\n'), h.out);
    assert.ok(h.out.includes('x\\u{9b}\\u{2028}\\u{202e}y'), h.out);
    assert.equal(h.out.split('\n').length, 8, 'a word made a line of its own');

    // an escape code written into a log line by hand
    at(b, () => tamper(logPath(b.file), 2, (o) => {
      o.signed.actor = nasty; o.signed.op = nasty; o.signed.ts = nasty; o.signed.seq = nasty; o.signed.changes[0].addr = nasty; o.text = { [nasty]: nasty };
    }));
    for (const command of ['verify', 'history']) {
      const r = await cli([command, b.file], { b });
      assert.doesNotMatch(r.out + r.err, RAW, command);
      assert.ok((r.out + r.err).includes(code), r.out + r.err);
    }

    // the paths: of the document, on the first line of an export, and in every kind of message
    const named = logged(undefined, process.platform === 'win32' ? 'doc.docx' : `d${ESC}[31m.docx`);
    const a = await audit(named);
    tamper(a.ledger, 0, (o) => { o.signed.path = nasty; });
    const results = [await a.check(), await cli(['verify', named.file], { b: named }), await cli([nasty], { b }), await cli(['verify', nasty], { b: named }),
      await cli(['history', path.join(named.home, nasty)], { b: named }), await cli(['verify', named.file, `--${nasty}`], { b: named }),
      await cli(['export', named.file, a.out], { b: named }), await cli(['export', named.file, path.join(tmp(), nasty)], { b: named }),
      await cli(['verify', path.join(tmp(), nasty), '--from', a.out], { b: named })];
    for (const r of results) assert.doesNotMatch(r.out + r.err, RAW);
    assert.ok(results[0].out.startsWith(`log made for: ${code}\n`), results[0].out);
  });

  test('export: the log and the public key only, the log 0600, and the fingerprint of that key', async () => {
    const b = logged();
    const a = await audit(b);
    assert.deepEqual(filesUnder(a.out), ['doc.docx.jsonl', 'key.pub']);
    at(b, () => assert.deepEqual(fs.readFileSync(a.ledger), fs.readFileSync(logPath(b.file))));
    assert.deepEqual(fs.readFileSync(a.key), fs.readFileSync(path.join(b.home, 'key.pub')));
    for (const f of [a.ledger, a.key]) assert.doesNotMatch(fs.readFileSync(f, 'utf8'), /PRIVATE/);
    if (process.platform !== 'win32') assert.equal(fs.statSync(a.ledger).mode & 0o777, 0o600);
    // the command prints real paths; the temp folder can sit behind a link (macOS /var)
    assert.equal(a.exported, `wrote ${fs.realpathSync(a.ledger)}\nwrote ${fs.realpathSync(a.key)}\nkey: ${fp(fs.readFileSync(a.key))}\n`
      + "The log holds the document's words: hand it over with the same care as the document.\n");
  });

  test('verify --from: checks out on another path with no store, and makes none', async () => {
    const b = logged();
    const a = await audit(b);
    const r = await a.check();
    assert.deepEqual([r.code, r.err], [0, '']);
    assert.ok(r.out.startsWith(`log made for: ${b.file}\nkey: ${fp(fs.readFileSync(a.key))}\nCompare it with the one the operator gives you`), r.out);
    assert.ok(r.out.endsWith(`\n${a.file}: ok\n`), r.out);
    assert.ok(!fs.existsSync(a.elsewhere.home), 'the store was made');
    // and with a relative folder and file
    const rel = await cli(['verify', 'doc.docx', '--from', path.relative(path.dirname(a.file), a.out)], { b: a.elsewhere, cwd: path.dirname(a.file) });
    assert.equal(rel.code, 0, rel.out + rel.err);
    // the store is not used when there is one: another store, with another key
    const other = logged();
    assert.equal((await cli(['verify', a.file, '--from', a.out], { b: other })).code, 0);
  });

  test('verify --from fails when a word, a line, the key or the document is changed', async () => {
    const cases = {
      word: [(a) => tamper(a.ledger, 1, (o) => { const k = Object.keys(o.text)[0]; o.text[k] += '!'; }), 1, /line 2: text does not match its hash/],
      line: [(a) => put(a.ledger, lines(a.ledger).filter((_, n) => n !== 0)), 1, /seq is 1, expected 0/],
      lastLine: [(a) => put(a.ledger, lines(a.ledger).slice(0, -1)), 1, /changed outside bareoffice/],
      actor: [(a) => tamper(a.ledger, 1, (o) => { o.signed.actor = 'b'; }), 1, /line 2: bad signature/],
      otherKey: [(a) => fs.writeFileSync(a.key, generateKeyPairSync('ed25519').publicKey.export({ type: 'spki', format: 'pem' })), 1, /line 1: bad signature/],
      noKey: [(a) => fs.rmSync(a.key), 1, /key\.pub missing/],
      document: [(a) => fs.writeFileSync(a.file, docx('Something else.')), 1, /changed outside bareoffice/],
      noDocument: [(a) => fs.rmSync(a.file), 1, /file unreadable/],
    };
    for (const [name, [change, code, re]] of Object.entries(cases)) {
      const a = await audit(logged());
      change(a);
      const r = await a.check();
      assert.equal(r.code, code, `${name}: ${r.out}${r.err}`);
      assert.match(r.out, re, name);
    }
    for (const bad of ['not a key', generateKeyPairSync('rsa', { modulusLength: 2048 }).publicKey.export({ type: 'spki', format: 'pem' })]) {
      const a = await audit(logged());
      fs.writeFileSync(a.key, bad);
      assertRefused(await a.check(), /^not an ed25519 public key: /);
    }
  });

  test('verify --from: with no path on the first line, none is claimed', async () => {
    const changes = [(a) => put(a.ledger, lines(a.ledger).slice(1)), (a) => tamper(a.ledger, 0, (o) => { delete o.signed.path; }), (a) => fs.writeFileSync(a.ledger, '')];
    for (const change of changes) {
      const a = await audit(logged());
      change(a);
      const r = await a.check();
      assert.equal(r.code, 1, r.out + r.err);
      assert.doesNotMatch(r.out, /log made for|undefined: |: undefined/);
      assert.match(r.out, /^key: sha256:/);
    }
  });

  test('verify --from: a renamed document is told which log was looked for', async () => {
    const a = await audit(logged());
    const renamed = path.join(path.dirname(a.file), 'renamed.docx');
    fs.renameSync(a.file, renamed);
    const r = await cli(['verify', renamed, '--from', a.out], { b: a.elsewhere });
    assert.equal(r.code, 1);
    assert.ok(r.out.includes(`no log for this file: looked for ${path.join(fs.realpathSync(a.out), 'renamed.docx.jsonl')}\n`), r.out);
  });

  test('export overwrites nothing: a ledger or another key already there is refused with nothing written', async () => {
    const b = logged();
    const a = await audit(b);
    const before = folderSnap(a.out);
    assertRefused(await cli(['export', b.file, a.out], { b }), /already there, not overwritten/);
    assert.deepEqual(folderSnap(a.out), before);

    const stranger = logged(undefined, 'other.docx'); // another store, so another key
    assertRefused(await cli(['export', stranger.file, a.out], { b: stranger }), /a different key\.pub is already there, nothing written/);
    assert.deepEqual(folderSnap(a.out), before);

    // a second document of the same store goes in beside the first
    const second = path.join(path.dirname(b.file), 'second.docx');
    fs.copyFileSync(b.file, second);
    at(b, () => bo.open(second, { actor: 'a' }));
    const r = await cli(['export', second, a.out], { b });
    assert.equal(r.code, 0, r.err);
    assert.match(r.out, /key\.pub was already there, with the same key\n/);
    assert.deepEqual(filesUnder(a.out), ['doc.docx.jsonl', 'key.pub', 'second.docx.jsonl']);
    assert.equal((await a.check()).code, 0);
  });

  test('export refusals write nothing: no log, a folder in the store, a folder that is a file', async () => {
    const b = logged();
    const out = path.join(tmp(), 'a', 'b');
    const none = box();
    assertRefused(await cli(['export', none.file, out], { b: none }), /^no log for this file\n$/);
    assert.ok(!fs.existsSync(path.dirname(out)));
    const before = filesUnder(b.home);
    assertRefused(await cli(['export', b.file, path.join(b.home, 'out')], { b }), /inside the bareoffice store/);
    assert.deepEqual(filesUnder(b.home), before);
    assert.ok(!fs.existsSync(path.join(b.home, 'out')));
    assertRefused(await cli(['export', b.file, b.file], { b }), /ENOTDIR|EEXIST|not a directory/);
  });

  test('export that fails half way leaves nothing of its own behind', async () => {
    const b = logged();
    // fails on making the second file, and says whether the first was there by then
    const preload = hook(`const open = fs.openSync; fs.openSync = (f, flags, ...a) => {
  if (flags === 'wx' && String(f).endsWith('key.pub')) throw new Error('planted: disk full, log written ' + fs.existsSync(String(f).replace('key.pub', 'doc.docx.jsonl')));
  return open(f, flags, ...a); };`);
    const base = tmp();
    assertRefused(await cli(['export', b.file, path.join(base, 'a', 'b')], { b, preload }), /^planted: disk full, log written true\n$/);
    assert.deepEqual(fs.readdirSync(base), []);
    // a folder that was there stays, with what was in it
    fs.writeFileSync(path.join(base, 'mine.txt'), 'mine');
    assertRefused(await cli(['export', b.file, base], { b, preload }), /disk full/);
    assert.deepEqual(fs.readdirSync(base), ['mine.txt']);
    // the write itself failing, after the file was made
    const write = hook(`const write = fs.writeFileSync; fs.writeFileSync = (f, ...a) => { if (typeof f === 'number') throw new Error('planted: disk full'); return write(f, ...a); };`);
    assertRefused(await cli(['export', b.file, base], { b, preload: write }), /disk full/);
    assert.deepEqual(fs.readdirSync(base), ['mine.txt']);
  });

  test('export: a file that appears after the check is neither overwritten nor removed', async () => {
    const b = logged();
    const out = fs.realpathSync(tmp());
    fs.writeFileSync(path.join(out, 'doc.docx.jsonl'), 'mine');
    const preload = hook(`const there = fs.existsSync; fs.existsSync = (f) => f !== ${JSON.stringify(path.join(out, 'doc.docx.jsonl'))} && there(f);`);
    assertRefused(await cli(['export', b.file, out], { b, preload }), /EEXIST/);
    assert.deepEqual(filesUnder(out), ['doc.docx.jsonl']);
    assert.equal(fs.readFileSync(path.join(out, 'doc.docx.jsonl'), 'utf8'), 'mine');
  });

  test('export waits for a write in flight', async () => {
    const b = logged();
    const ledger = at(b, () => logPath(b.file));
    fs.writeFileSync(`${ledger}.lock`, String(process.pid)); // a live writer: this process
    const out = path.join(tmp(), 'out');
    assertRefused(await cli(['export', b.file, out], { b }), /ledger is busy/);
    assert.ok(!fs.existsSync(out));
  });

  test('long output into a pipe is whole, and a reader that stops early is not an error', async () => {
    const b = box();
    at(b, () => {
      const d = bo.open(b.file, { actor: 'a' });
      for (let i = 0; i < 40; i += 1) bo.edit(d, { op: 'replace', chunk: d.ids[0].id, text: `${i} ${'word '.repeat(4000)}` }, { actor: 'a' });
    });
    const slow = spawn(process.execPath, [CLI, 'history', b.file], { env: { ...process.env, BAREOFFICE_HOME: b.home } });
    let out = '';
    await new Promise((r) => setTimeout(r, 1500)); // nobody reads for a while: the pipe fills
    slow.stdout.setEncoding('utf8').on('data', (d) => { out += d; });
    assert.equal(await new Promise((r) => slow.on('close', r)), 0);
    assert.ok(out.length > 1_000_000 && out.endsWith('a: 40 edits, 1 open\n'), `${out.length}`);

    const head = spawn(process.execPath, [CLI, 'history', b.file], { env: { ...process.env, BAREOFFICE_HOME: b.home } });
    let err = '';
    head.stderr.on('data', (d) => { err += d; });
    head.stdout.once('data', () => head.stdout.destroy());
    assert.equal(await new Promise((r) => head.on('close', r)), 0, err);
    assert.equal(err, '');
  });

  test('mcp is the same server: the same bytes over the protocol, and its own refusals', async () => {
    const b = box();
    const call = (id, method, params) => JSON.stringify({ jsonrpc: '2.0', id, method, params });
    const input = `${[call(1, 'initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 't' } }), call(2, 'tools/list'),
      call(3, 'tools/call', { name: 'verify', arguments: { file: b.file } }), 'not json'].join('\n')}\n`;
    const [ours, direct] = [await cli(['mcp', '--actor', 'x'], { b, input }), await node([SERVER, '--actor', 'x'], { b, input })];
    assert.equal(ours.code, 0, ours.err);
    assert.equal(ours.out, direct.out);
    assert.equal(ours.out.trim().split('\n').length, 4);
    for (const args of [['mcp'], ['mcp', '--actor', 'x', 'extra'], ['mcp', '--help']]) assertRefused(await cli(args, { b, input }), /usage: bareoffice mcp --actor <name>/);
    assertRefused(await cli(['mcp', '--actor', 'x', '--folder', path.join(b.home, 'none')], { b, input }), /inside the bareoffice store/);
  });
});
