// The check of one ledger against one document: what `verify` does in the store and `bareoffice verify --from` does on an
// exported copy. One implementation for both. Reads only. Not public API.
import { verify as edVerify } from 'node:crypto';
import fs from 'node:fs';
import { sha, rootOf } from './merkle.js';
import { loadDocx } from './docx.js';
import { applyChanges } from './chunks.js';
import { readLedger, readSettled, canon, lineHash } from './store.js';

/** @typedef {import('./types.js').LogLine} LogLine */

/** Largest file we read whole. Bigger is refused before any read. */
const MAX_FILE_BYTES = 128 * 1024 * 1024;

/** Read a guarded document path. The size is checked before the read. @param {string} real */
export function readDocFile(real) {
  const st = fs.statSync(real);
  if (!st.isFile()) throw new Error(`not a regular file: ${real}`);
  if (st.size > MAX_FILE_BYTES) throw new Error(`file too large (over ${MAX_FILE_BYTES} bytes): ${real}`);
  return fs.readFileSync(real);
}

/**
 * Is a parsed line `n` too misshapen to read without a throw, as a hand-damaged one can be? For verify and history alike.
 * @param {any} o
 * @param {number} n counted from 0; line 0 carries the chunk list
 */
export function badShape(o, n) {
  const s = o?.signed;
  return !s || typeof s !== 'object' || typeof o.sig !== 'string' || !Array.isArray(s.changes) || !s.changes.every((c) => c && typeof c === 'object')
    || !!(s.seq && typeof s.seq === 'object') || (n === 0 && Array.isArray(s.ids) && !s.ids.every((x) => typeof x?.h === 'string'));
}

/**
 * Replay the ledger and check it against the document. Never throws on a damaged ledger or document, it reports.
 * `madeFor` is the path on the first line; with `samePath` it must be `real`, without it an exported copy may be anywhere.
 * @param {{real: string, ledger: string, pub: import('node:crypto').KeyObject|null, samePath: boolean}} what `real` is the guarded path of the document
 * @returns {{result: {ok: boolean, problems: string[], redacted?: {line: number, hash: string}[]}, madeFor: string|undefined}}
 */
export function checkLedger({ real, ledger, pub, samePath }) {
  /** @type {string[]} */ const problems = [];
  /** @type {{line: number, hash: string}[]} */ const redacted = [];
  /** @type {string|undefined} */ let madeFor;
  // the ledger and the file are read together with no write in flight (readSettled takes no lock and writes nothing)
  /** @type {Buffer|null} */ let buf = null;
  /** @type {Error|null} */ let bufErr = null;
  const { lines, torn } = readSettled(ledger, () => {
    buf = null; bufErr = null;
    try { buf = readDocFile(real); } catch (e) { bufErr = /** @type {Error} */ (e); }
    return readLedger(ledger);
  });
  if (torn) problems.push('ledger ends in a torn line (interrupted append): open the file again to repair it');
  if (!pub) problems.push('key.pub missing');
  /** @type {LogLine|null} */ let prev = null;
  /** @type {import('./types.js').Chunk[]|null} */ let ids = null; // the ledger replayed so far; null once it stops fitting
  lines.forEach((raw, n) => {
    const at = `line ${n + 1}`;
    /** @type {LogLine} */ let o;
    try { o = JSON.parse(raw); } catch { problems.push(`${at}: not valid JSON`); prev = null; ids = null; return; }
    // everything read below without a try must have a shape that cannot throw on a hand-damaged line
    if (badShape(o, n)) {
      problems.push(`${at}: malformed (bad or missing signed part, signature, seq, changes or ids)`); prev = null; ids = null; return;
    }
    const s = o.signed;
    if (s.seq !== n) problems.push(`${at}: seq is ${s.seq}, expected ${n} (line missing or reordered)`);
    if (s.prev !== (prev ? lineHash(prev) : null)) problems.push(`${at}: prev hash does not match the line before (chain broken)`);
    if (prev && s.root_before !== prev.signed.root_after) problems.push(`${at}: root_before is not the previous root_after`);
    const ok = pub && o.sig.startsWith('ed25519:') && edVerify(null, Buffer.from(canon(s)), pub, Buffer.from(o.sig.slice(8), 'base64'));
    if (!ok) problems.push(`${at}: bad signature`);
    // the chunk list: the first line carries it, every later line changes it, and the root says whether that fits
    const changed = s.changes.some((c) => c.before !== c.after);
    try {
      if (n === 0) {
        madeFor = s.path;
        if (s.op !== 'open' || (samePath && s.path !== real) || !Array.isArray(s.ids)) problems.push(`${at}: the first line must be an open line for ${real}`);
        ids = /** @type {import('./types.js').Chunk[]} */ (s.ids).map((x) => ({ id: x.id, h: x.h }));
      } else if (ids) ids = applyChanges(ids, s.changes);
      if (ids && (n === 0 || changed) && rootOf(ids) !== s.root_after) problems.push(`${at}: the chunk list does not hash to root_after`);
    } catch { problems.push(`${at}: its changes do not fit the chunk list`); ids = null; }
    if (n > 0 && !changed && s.root_after !== s.root_before) problems.push(`${at}: root changed with no change`);
    // text: not signed. Mismatch = tampering; blank or missing = redaction
    const text = o.text ?? {};
    if (typeof text !== 'object' || Array.isArray(text)) problems.push(`${at}: text is not a map`);
    else {
      for (const [k, v] of Object.entries(text)) {
        if (!/^sha256:[0-9a-f]{64}$/.test(k)) problems.push(`${at}: text key is not a hash: ${k.slice(0, 20)}`);
        else if (typeof v === 'string' && `sha256:${sha(v)}` === k) continue;
        else if (v === '' || v === null) redacted.push({ line: n + 1, hash: k });
        else problems.push(`${at}: text does not match its hash ${k.slice(0, 19)} (tampered)`);
      }
      const want = [...s.changes.flatMap((c) => [c.before, c.after]), ...(n === 0 && Array.isArray(s.ids) ? s.ids.map((x) => `sha256:${x.h}`) : [])];
      if (s.op === 'cite') {
        const qh = s.quote_hash;
        if (typeof qh !== 'string' || !/^sha256:[0-9a-f]{64}$/.test(qh)) problems.push(`${at}: cite line has no valid quote_hash`);
        else {
          want.push(qh);
          const allowed = new Set(want);
          for (const k of Object.keys(text)) if (!allowed.has(k)) problems.push(`${at}: cite text holds words that are not the signed quote_hash (swapped quote)`);
        }
      }
      for (const h of new Set(want)) if (typeof h === 'string' && !(h in text)) redacted.push({ line: n + 1, hash: h });
    }
    prev = o;
  });
  const last = prev;
  if (!last) { problems.push('ledger is empty or unreadable at the end'); return { result: { ok: false, problems }, madeFor }; }
  const lastSigned = /** @type {LogLine} */ (last).signed;
  if (bufErr) problems.push(`file unreadable: ${/** @type {Error} */ (bufErr).message}`);
  if (buf && `sha256:${sha(buf)}` !== lastSigned.file_after) problems.push('file on disk differs from last logged state (changed outside bareoffice)');
  if (buf && ids) {
    try {
      const { hs } = loadDocx(buf);
      const now = /** @type {import('./types.js').Chunk[]} */ (ids);
      if (hs.length !== now.length) problems.push(`file has ${hs.length} paragraphs, the ledger has ${now.length}`);
      else if (rootOf(now.map((x, k) => ({ id: x.id, h: hs[k] }))) !== lastSigned.root_after) problems.push('root recomputed from the file differs from last logged root_after');
    } catch (e) { problems.push(`file unreadable: ${/** @type {Error} */ (e).message}`); }
  }
  return { result: { ok: problems.length === 0, problems, ...(redacted.length ? { redacted } : {}) }, madeFor };
}
