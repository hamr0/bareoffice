// D15: every path goes through one guard; nothing that resolves inside the store is readable or writable.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import * as bo from '../src/index.js';
import { guardPath, toSlash } from '../src/guard.js';
import { ledgerPath } from '../src/store.js';
import { A, sandbox, fixture, refused, tmp, logPath } from './helpers.js';

const DENIED = /path denied/;

test('guard: refuses non-strings, empty, ~ and relative paths, with nothing written', () => {
  const { file } = sandbox(fixture('fixture'));
  for (const bad of [undefined, null, 42, {}, '', '~', '~/x.docx', '~root/x.docx', 'doc.docx', './doc.docx', '../doc.docx']) {
    refused(file, () => bo.open(/** @type {any} */ (bad), A), DENIED);
    if (typeof bad === 'string' && bad !== '' && !bad.startsWith('~')) assert.throws(() => bo.open(bad, A), /must be absolute/, bad);
    assert.throws(() => bo.verify(/** @type {any} */ (bad)), DENIED);
    assert.throws(() => bo.history(/** @type {any} */ (bad)), DENIED);
  }
});

test('guard: a path inside the store is refused for open, verify and history, however it is spelled', () => {
  const { file, home } = sandbox(fixture('fixture'));
  bo.open(file, A);
  const key = path.join(home, 'key');
  const log = logPath(file);
  for (const p of [key, log, home, path.join(home, 'nothing-yet.docx'), `${home}/../store/key`, path.join(home, 'a', '..', 'key'), `${home}//key`]) {
    refused(file, () => bo.open(p, A), DENIED);
    assert.throws(() => bo.verify(p), DENIED, p);
    assert.throws(() => bo.history(p), DENIED, p);
  }
  assert.equal(guardPath(file), file, 'a path outside the store passes and comes back resolved');
});

test('guard: a symlink INTO the store is refused (file link, directory link, and a link to a link)', () => {
  const { dir, file, home } = sandbox(fixture('fixture'));
  bo.open(file, A);
  const key = path.join(home, 'key');
  const before = fs.readFileSync(key);
  const fileLink = path.join(dir, 'to-key.docx');
  const dirLink = path.join(dir, 'to-store');
  const chain = path.join(dir, 'chain.docx');
  fs.symlinkSync(key, fileLink);
  fs.symlinkSync(home, dirLink);
  fs.symlinkSync(fileLink, chain);
  for (const p of [fileLink, path.join(dirLink, 'key'), path.join(dirLink, 'new-file.docx'), chain]) {
    refused(file, () => bo.open(p, A), /inside the bareoffice store/);
    assert.throws(() => bo.verify(p), /inside the bareoffice store/, p);
    assert.throws(() => bo.history(p), /inside the bareoffice store/, p);
  }
  assert.deepEqual(fs.readFileSync(key), before);
});

test('guard: a link swapped in AFTER open is caught when edit and cite use the path again', () => {
  const { file, home } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const key = path.join(home, 'key');
  const keyBefore = fs.readFileSync(key);
  fs.rmSync(file);
  fs.symlinkSync(key, file);
  refused(key, () => bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'x' }, A), /inside the bareoffice store/);
  refused(key, () => bo.cite(doc, doc.ids[3].id, 'Paragraph', A), /inside the bareoffice store/);
  assert.deepEqual(fs.readFileSync(key), keyBefore);
});

test('guard: dangling symlink, symlink loop and unreadable directory are denied', () => {
  const { dir, file } = sandbox(fixture('fixture'));
  const dangling = path.join(dir, 'dangling.docx');
  fs.symlinkSync(path.join(dir, 'does-not-exist.docx'), dangling);
  refused(file, () => bo.open(dangling, A), /DANGLING/);
  const a = path.join(dir, 'loop-a'); const b = path.join(dir, 'loop-b');
  fs.symlinkSync(b, a); fs.symlinkSync(a, b);
  refused(file, () => bo.open(a, A), /ELOOP/);
  refused(file, () => bo.open(path.join(a, 'x.docx'), A), /ELOOP/);
  if (process.getuid?.() !== 0 && process.platform !== 'win32') { // root and Windows ignore chmod 000
    const locked = path.join(dir, 'locked');
    fs.mkdirSync(locked);
    fs.writeFileSync(path.join(locked, 'x.docx'), 'x');
    fs.chmodSync(locked, 0o000);
    try { refused(file, () => bo.open(path.join(locked, 'x.docx'), A), /EACCES/); } finally { fs.chmodSync(locked, 0o755); }
  }
});

test('guard: a symlink to a document OUTSIDE the store is followed and the real path is used', () => {
  const { dir, file } = sandbox(fixture('fixture'));
  const link = path.join(dir, 'link.docx');
  fs.symlinkSync(file, link);
  assert.equal(guardPath(link), file);
  const doc = bo.open(link, A);
  assert.equal(doc.path, file);
  assert.equal(bo.verify(link).ok, true);
  assert.equal(bo.verify(file).ok, true, 'the link and the file are one document');
});

test('guard: a relative BAREOFFICE_HOME is refused, and a store home that is itself a symlink still guards its target', () => {
  const { dir, file } = sandbox(fixture('fixture'));
  process.env.BAREOFFICE_HOME = 'relative/store';
  assert.throws(() => bo.open(file, A), /BAREOFFICE_HOME must be an absolute path/);
  const realStore = path.join(tmp(), 'real-store');
  fs.mkdirSync(realStore);
  fs.writeFileSync(path.join(realStore, 'secret'), 's');
  const homeLink = path.join(dir, 'home-link');
  fs.symlinkSync(realStore, homeLink);
  process.env.BAREOFFICE_HOME = homeLink;
  assert.throws(() => bo.open(path.join(realStore, 'secret'), A), /inside the bareoffice store/);
  assert.throws(() => bo.open(path.join(homeLink, 'secret'), A), /inside the bareoffice store/);
});

test('guard: on POSIX a backslash is a filename character, so a\\b.docx and a/b.docx are two documents with two ledgers', { skip: process.platform === 'win32' && 'a backslash is a separator on Windows' }, () => {
  const { dir } = sandbox(fixture('fixture'));
  fs.mkdirSync(path.join(dir, 'a'));
  const slash = path.join(dir, 'a', 'b.docx');
  const back = `${dir}/a\\b.docx`;
  fs.copyFileSync(fixture('fixture'), slash);
  fs.copyFileSync(fixture('fixture'), back);
  const slashBefore = fs.readFileSync(slash);
  const doc = bo.open(back, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[0].id, text: 'Only the backslash file.' }, A);
  assert.deepEqual(fs.readFileSync(slash), slashBefore, 'the a/b.docx file was touched through the backslash name');
  assert.notDeepEqual(fs.readFileSync(back), slashBefore, 'the backslash file did not change');
  assert.throws(() => bo.history(slash), /no log for this file/, 'a/b.docx shares the ledger of a\\b.docx');
  assert.ok(fs.existsSync(ledgerPath(fs.realpathSync(back))) && !fs.existsSync(ledgerPath(fs.realpathSync(slash))));
});

test('ledgerPath and toSlash: a backslash is a separator only when the platform says so; drive and UNC mirror as before', () => {
  assert.equal(toSlash('C:\\x\\a.docx', true), 'C:/x/a.docx');
  assert.equal(toSlash('C:\\x\\a.docx', false), 'C:\\x\\a.docx');
  const home = process.env.BAREOFFICE_HOME;
  assert.equal(ledgerPath('C:/x/a.docx'), path.join(home, 'C/x/a.docx.jsonl'));
  assert.equal(ledgerPath('//srv/share/a.docx'), path.join(home, 'UNC/srv/share/a.docx.jsonl'));
  assert.equal(ledgerPath('/d/a.docx'), path.join(home, 'd/a.docx.jsonl'));
});
