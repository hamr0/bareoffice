// Shared test helpers. Every test gets its own BAREOFFICE_HOME in a temp dir.
import { createHash } from 'node:crypto';
import { deflateRawSync, crc32 } from 'node:zlib';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import assert from 'node:assert/strict';
import { readZip, entryData } from '../src/zip.js';
import { paragraphs } from '../src/docx.js';

export const FIXTURES = path.join(path.dirname(fileURLToPath(import.meta.url)), 'fixtures');
export const fixture = (name) => path.join(FIXTURES, `${name}.docx`);
export const A = { actor: 'agent:t' };
export const sha = (b) => createHash('sha256').update(b).digest('hex');
// Every folder tmp() made is removed when the test process exits. Cleaning up never throws, so it cannot change the result of a run.
const made = [];
const rm = (d) => fs.rmSync(d, { recursive: true, force: true, maxRetries: 5 });
// lstat, never stat: a link is not opened or entered, so nothing outside the folder is touched.
const openModes = (d) => { if (!fs.lstatSync(d).isDirectory()) return; fs.chmodSync(d, 0o700); for (const n of fs.readdirSync(d)) openModes(path.join(d, n)); };
const remove = (d) => { try { rm(d); } catch { try { openModes(d); rm(d); } catch { /* left behind */ } } };
export const tmp = () => {
  if (!made.length) process.on('exit', () => made.forEach(remove));
  made.push(fs.mkdtempSync(path.join(os.tmpdir(), 'bo-')));
  return made.at(-1);
};
const noModes = process.getuid?.() === 0 ? 'root ignores file modes' : process.platform === 'win32' ? 'Windows has no POSIX file modes (chmod is a no-op)' : '';
export const skipRoot = noModes ? { skip: noModes } : {};

/** One run of typed text, and one field character (`extra`: what it holds, such as <w:ffData>). */
export const T = (t, rPr = '') => `<w:r>${rPr}<w:t xml:space="preserve">${t}</w:t></w:r>`;
export const FC = (type, extra = '') => `<w:r><w:fldChar w:fldCharType="${type}"${extra ? `>${extra}</w:fldChar>` : '/>'}</w:r>`;

/** A fresh store + a private copy of a file (or raw bytes) to work on. */
export function sandbox(src, name = 'doc.docx') {
  const dir = tmp();
  process.env.BAREOFFICE_HOME = path.join(dir, 'store');
  const file = path.join(dir, name);
  if (Buffer.isBuffer(src)) fs.writeFileSync(file, src); else fs.copyFileSync(src, file);
  return { dir, file: fs.realpathSync(file), home: process.env.BAREOFFICE_HOME };
}

export const docXml = (file) => {
  const z = readZip(fs.readFileSync(file));
  return entryData(z.entries.find((e) => e.name === 'word/document.xml')).toString('utf8');
};
/** The text of every paragraph. */
export const texts = (file) => paragraphs(docXml(file)).map((p) => p.text);
/** Where the ledger of `file` must be: computed here from the spec, not by src/store.js. A drive letter becomes a folder (`C:\x` -> `C/x`). */
export const logPath = (file) => path.join(process.env.BAREOFFICE_HOME, `${fs.realpathSync(file).replace(/^([A-Za-z]):/, '$1')}.jsonl`);
/** The ledger as written: [{signed, sig, text}, ...]. */
export const rawLines = (file) => fs.readFileSync(logPath(file), 'utf8').trim().split('\n').map((l) => JSON.parse(l));
/** The ledger flattened for assertions: the signed fields, plus `sig` and `text`. */
export const logLines = (file) => rawLines(file).map((l) => ({ ...l.signed, sig: l.sig, text: l.text }));
/** Every file under `dir`, relative and sorted: what bareoffice has written. */
export const filesUnder = (dir) => walk(dir).map(([f]) => f.split(path.sep).join('/')).sort();

const walk = (d, base = d) => (fs.existsSync(d) ? fs.readdirSync(d, { withFileTypes: true }).flatMap((e) => (
  e.isDirectory() ? walk(path.join(d, e.name), base) : [[path.relative(base, path.join(d, e.name)), sha(fs.readFileSync(path.join(d, e.name)))]])) : []);
/** Everything a refused call must leave alone. */
export const snap = (file) => ({ file: fs.existsSync(file) ? fs.readFileSync(file) : null, store: walk(process.env.BAREOFFICE_HOME) });
/** `fn` must throw an error matching `re`, and the file and the whole store must be byte-identical afterwards. */
export function refused(file, fn, re) {
  const b = snap(file);
  assert.throws(fn, re);
  const a = snap(file);
  assert.deepEqual(a.file, b.file, 'the document changed after a refusal');
  assert.deepEqual(a.store, b.store, 'the store (ledger, key) changed after a refusal');
}
export const idOf = (doc, file, startsWith) => doc.ids[paragraphs(docXml(file)).findIndex((p) => p.text.startsWith(startsWith))].id;

// ---- hand-built zips (independent of src/zip.js, so the reader is tested against someone else's writer)
export function makeZip(entries) {
  const locals = []; const centrals = []; let off = 0;
  for (const e of entries) {
    const name = Buffer.from(e.name);
    const comp = e.rawComp ?? deflateRawSync(e.data);
    const crc = e.crc ?? crc32(e.data);
    const unc = e.declUncomp ?? e.data.length;
    const l = Buffer.alloc(30); l.writeUInt32LE(0x04034b50, 0); l.writeUInt16LE(20, 4); l.writeUInt16LE(e.flags ?? 0, 6); l.writeUInt16LE(8, 8);
    l.writeUInt32LE(crc, 14); l.writeUInt32LE(comp.length, 18); l.writeUInt32LE(unc, 22); l.writeUInt16LE(name.length, 26);
    const c = Buffer.alloc(46); c.writeUInt32LE(0x02014b50, 0); c.writeUInt16LE(20, 4); c.writeUInt16LE(20, 6); c.writeUInt16LE(e.flags ?? 0, 8); c.writeUInt16LE(8, 10);
    c.writeUInt32LE(crc, 16); c.writeUInt32LE(comp.length, 20); c.writeUInt32LE(unc, 24); c.writeUInt16LE(name.length, 28); c.writeUInt32LE(off, 42);
    const local = Buffer.concat([l, name, comp]);
    locals.push(local); centrals.push(Buffer.concat([c, name])); off += local.length;
  }
  const cd = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22); eocd.writeUInt32LE(0x06054b50, 0); eocd.writeUInt16LE(entries.length, 8); eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(cd.length, 12); eocd.writeUInt32LE(off, 16);
  return Buffer.concat([...locals, cd, eocd]);
}
export const bodyXml = (inner) => `<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${inner}</w:body></w:document>`;
/** A minimal docx whose body is `inner`; extra entries / overrides for the main part via `extra`. */
export const miniDocx = (inner = '<w:p><w:r><w:t>hello</w:t></w:r></w:p>', extra = {}, more = []) => makeZip([
  { name: 'word/document.xml', data: Buffer.from(bodyXml(inner)), ...extra }, ...more]);
export const good = () => fs.readFileSync(fixture('fixture'));
/** Patch bytes of the central record of `name` (offset inside the 46-byte record). */
export function patchCentral(buf, name, at, write) {
  const e = readZip(buf).entries.find((x) => x.name === name);
  const pos = buf.indexOf(e.central);
  assert.ok(pos > 0);
  const out = Buffer.from(buf); write(out, pos + at); return out;
}
