// bareoffice Module 0: docx chunks (paragraphs) with stable IDs, an RFC 6962 Merkle root, and a signed
// hash-chained JSONL ledger, one file per document. Public API: open, edit, cite, checkCite, verify, history.
import { verify as edVerify } from 'node:crypto';
import fs from 'node:fs';
import { sha, rootOf, proveChunk, checkCite } from './merkle.js';
import { guardPath } from './guard.js';
import { entryData, replaceEntry } from './zip.js';
import { DOC_XML, loadDocx, paragraphs, replaceText, insertAfter, insertBefore, deleteParagraph } from './docx.js';
import { newId, diff, applyChanges, replay } from './chunks.js';
import {
  writeAtomic, tempName, publicKey, signingKey, ledgerPath, readLedger, repairTornTail, appendLine,
  canon, lineHash, textMap, findText,
} from './store.js';

export { checkCite };

/** Largest file we read whole. Bigger is refused before any read. */
const MAX_FILE_BYTES = 128 * 1024 * 1024;

/**
 * @typedef {import('./types.js').Doc} Doc
 * @typedef {import('./types.js').Op} Op
 * @typedef {import('./types.js').Citation} Citation
 * @typedef {import('./types.js').LogLine} LogLine
 */

/** The caller names the actor (Module 1 fixes it at start-up). `unknown` is reserved for `outside` lines. */
function checkActor(/** @type {unknown} */ actor) {
  if (typeof actor !== 'string' || actor === '' || actor === 'unknown' || /[\u0000-\u001F]/.test(actor)) {
    throw new Error('actor must be a non-empty string other than "unknown"');
  }
}

/** Read a guarded document path. The size is checked before the read. @param {string} real */
function readDocFile(real) {
  const st = fs.statSync(real);
  if (!st.isFile()) throw new Error(`not a regular file: ${real}`);
  if (st.size > MAX_FILE_BYTES) throw new Error(`file too large (over ${MAX_FILE_BYTES} bytes): ${real}`);
  return fs.readFileSync(real);
}

/** Macro-enabled files (.docm) are readable but never edited (D18): by extension, by content type, by a VBA part. */
function isMacro(/** @type {import('./zip.js').Zip} */ zip, /** @type {string} */ real) {
  if (/\.docm$/i.test(real) || zip.entries.some((e) => e.name === 'word/vbaProject.bin')) return true;
  const ct = zip.entries.find((e) => e.name === '[Content_Types].xml');
  return !!ct && entryData(ct).toString('utf8').includes('macroEnabled');
}

/** The ledger's lines, parsed. A line that is not JSON is reported by verify; open() cannot go on. @param {string} ledger */
function readLines(ledger) {
  try { return /** @type {LogLine[]} */ (readLedger(ledger).lines.map((l) => JSON.parse(l))); } catch { throw new Error('ledger has a line that is not valid JSON: run verify'); }
}

/**
 * Open a docx: assign IDs on first sight, log an `outside` line if the file changed behind our back, then log `open`.
 * The IDs are never cached: they are the ledger replayed (first line's list, then every line's changes).
 * @param {string} file absolute path
 * @param {{actor: string}} opts
 * @returns {Doc}
 */
export function open(file, { actor } = /** @type {any} */ ({})) {
  checkActor(actor);
  const real = guardPath(file);
  const buf = readDocFile(real);
  const { zip, paras, hs } = loadDocx(buf);
  const readOnly = isMacro(zip, real);
  signingKey(); // after parsing (a bad file creates nothing), before any write (a missing key fails here)
  fs.rmSync(tempName(real), { force: true }); // what a hard kill in the middle of an atomic write leaves behind
  const fileHash = sha(buf);
  const ledger = ledgerPath(real);
  repairTornTail(ledger);
  const lines = readLines(ledger);
  /** @type {Doc} */
  const doc = { path: real, ledger, fileHash, ids: [], readOnly };
  if (!lines.length) {
    doc.ids = hs.map((h) => ({ id: newId(), h }));
    const root = rootOf(doc.ids);
    appendLine(ledger, {
      actor, op: 'open', changes: [], text: textMap(paras.map((p) => p.text)), rootBefore: root, rootAfter: root,
      fileAfter: `sha256:${fileHash}`, first: { path: real, ids: doc.ids },
    });
    return doc;
  }
  const last = lines[lines.length - 1];
  /** @type {import('./types.js').Chunk[]|null} */ let ids = null;
  try { ids = replay(lines); } catch { /* reported below */ }
  if (!ids || rootOf(ids) !== last.signed.root_after) throw new Error('ledger does not replay to its last root: run verify');
  if (`sha256:${fileHash}` !== last.signed.file_after) {
    const changes = diff(ids, hs);
    const next = applyChanges(ids, changes);
    if (next.length !== hs.length || next.some((x, k) => x.h !== hs[k])) throw new Error('internal error: outside diff does not match the file');
    const now = new Map(hs.map((h, k) => [`sha256:${h}`, paras[k].text]));
    /** @type {Record<string,string>} */ const text = {};
    for (const c of changes) for (const h of [c.before, c.after]) if (h) { const t = now.get(h) ?? findText(lines, h); if (t !== null && t !== undefined) text[h] = t; }
    appendLine(ledger, { actor: 'unknown', op: 'outside', changes, text, rootBefore: rootOf(ids), rootAfter: rootOf(next), fileAfter: `sha256:${fileHash}` });
    ids = next;
  }
  doc.ids = ids;
  const root = rootOf(ids);
  appendLine(ledger, { actor, op: 'open', changes: [], text: {}, rootBefore: root, rootAfter: root, fileAfter: `sha256:${fileHash}` });
  return doc;
}

/** The file must still be what open() saw. The path is checked again: a link may have been swapped in since. */
function assertFresh(/** @type {Doc} */ doc) {
  const buf = readDocFile(guardPath(doc.path));
  if (sha(buf) !== doc.fileHash) throw new Error('file changed since open: open it again');
  return buf;
}

/**
 * Edit one chunk in place. Write order is intent first: the signed ledger line, then the file (atomic). The line is
 * the intent; if the file never follows, the next open() logs the difference as `outside`.
 * @param {Doc} doc
 * @param {Op} op
 * @param {{actor: string}} opts
 * @returns {void}
 */
export function edit(doc, op, { actor } = /** @type {any} */ ({})) {
  checkActor(actor);
  if (doc.readOnly) throw new Error('macro-enabled file: edit refused');
  const buf = assertFresh(doc);
  signingKey(); // fail before anything is written
  const { zip, xml, paras } = loadDocx(buf);
  const at = (/** @type {unknown} */ cid) => {
    const i = doc.ids.findIndex((x) => x.id === cid);
    if (i < 0) throw new Error(`no such chunk: ${cid}`);
    return i;
  };
  /** @type {string} */ let next;
  /** @type {import('./types.js').Change} */ let change;
  /** @type {string[]} */ let texts;
  const old = (/** @type {number} */ i) => `sha256:${doc.ids[i].h}`;
  if (op.op === 'replace') {
    const i = at(op.chunk);
    next = replaceText(xml, paras[i], op.text);
    change = { chunk: op.chunk, addr: `p:${i + 1}`, before: old(i), after: `sha256:${sha(op.text)}` };
    texts = [paras[i].text, op.text];
  } else if (op.op === 'insertAfter' || op.op === 'insertBefore') {
    const i = at(op.chunk);
    next = (op.op === 'insertAfter' ? insertAfter : insertBefore)(xml, paras[i], op.text);
    change = { chunk: newId(), addr: `p:${(op.op === 'insertAfter' ? i + 1 : i) + 1}`, before: null, after: `sha256:${sha(op.text)}` };
    texts = [op.text];
  } else if (op.op === 'delete') {
    const i = at(op.chunk);
    next = deleteParagraph(xml, paras[i]);
    change = { chunk: op.chunk, addr: `p:${i + 1}`, before: old(i), after: null };
    texts = [paras[i].text];
  } else throw new Error(`unknown op: ${/** @type {any} */ (op).op}`);
  if (next === xml) throw new Error('edit changes nothing');
  const ids = applyChanges(doc.ids, [change]);
  // Safety net: the edited file must parse to exactly the chunk list we are about to log.
  const after = paragraphs(next).map((p) => sha(p.text));
  if (after.length !== ids.length || after.some((h, k) => h !== ids[k].h)) throw new Error('edit would not apply cleanly: refused');
  const out = replaceEntry(zip, DOC_XML, Buffer.from(next, 'utf8'));
  const rootBefore = rootOf(doc.ids);
  appendLine(doc.ledger, { actor, op: op.op, changes: [change], text: textMap(texts), rootBefore, rootAfter: rootOf(ids), fileAfter: `sha256:${sha(out)}` });
  try {
    writeAtomic(doc.path, out, fs.statSync(doc.path).mode & 0o777);
  } catch (e) {
    throw new Error(`edit is logged but the file could not be written (${/** @type {Error} */ (e).message}): open the file again`);
  }
  doc.ids = ids;
  doc.fileHash = sha(out);
}

/**
 * Inclusion proof for one chunk against the document root. Logged as a `cite` line (before == after: nothing changed).
 * @param {Doc} doc
 * @param {string} chunkId
 * @param {{actor: string}} opts
 * @returns {Citation}
 */
export function cite(doc, chunkId, { actor } = /** @type {any} */ ({})) {
  checkActor(actor);
  const buf = assertFresh(doc);
  const index = doc.ids.findIndex((x) => x.id === chunkId);
  if (index < 0) throw new Error(`no such chunk: ${chunkId}`);
  const proof = proveChunk(doc.ids, index);
  appendLine(doc.ledger, {
    actor, op: 'cite', changes: [{ chunk: chunkId, addr: `p:${index + 1}`, before: proof.chunk_hash, after: proof.chunk_hash }],
    text: textMap([loadDocx(buf).paras[index].text]), rootBefore: proof.doc_root, rootAfter: proof.doc_root, fileAfter: `sha256:${doc.fileHash}`,
  });
  return proof;
}

/**
 * Replay the ledger and check it against the file. Reads only; never throws on a damaged document, it reports.
 * A blanked or removed `text` entry is redaction, not tampering: it is listed in `redacted`, and `ok` stays true.
 * A `text` entry that does not hash to its key is tampering.
 * @param {string} file absolute path
 * @returns {{ok: boolean, problems: string[], redacted?: {line: number, hash: string}[]}}
 */
export function verify(file) {
  /** @type {string[]} */ const problems = [];
  /** @type {{line: number, hash: string}[]} */ const redacted = [];
  const real = guardPath(file);
  const ledger = ledgerPath(real);
  if (!fs.existsSync(ledger)) return { ok: false, problems: ['no log for this file'] };
  const { lines, torn } = readLedger(ledger);
  if (torn) problems.push('ledger ends in a torn line (interrupted append): open the file again to repair it');
  const pub = publicKey();
  if (!pub) problems.push('key.pub missing');
  /** @type {LogLine|null} */ let prev = null;
  /** @type {import('./types.js').Chunk[]|null} */ let ids = null; // the ledger replayed so far; null once it stops fitting
  lines.forEach((raw, n) => {
    const at = `line ${n + 1}`;
    /** @type {LogLine} */ let o;
    try { o = JSON.parse(raw); } catch { problems.push(`${at}: not valid JSON`); prev = null; ids = null; return; }
    const s = o?.signed;
    if (!s || typeof s !== 'object' || typeof o.sig !== 'string' || !Array.isArray(s.changes)) { problems.push(`${at}: malformed (no signed part, signature or changes)`); prev = null; ids = null; return; }
    if (s.seq !== n) problems.push(`${at}: seq is ${s.seq}, expected ${n} (line missing or reordered)`);
    if (s.prev !== (prev ? lineHash(prev) : null)) problems.push(`${at}: prev hash does not match the line before (chain broken)`);
    if (prev && s.root_before !== prev.signed.root_after) problems.push(`${at}: root_before is not the previous root_after`);
    const ok = pub && o.sig.startsWith('ed25519:') && edVerify(null, Buffer.from(canon(s)), pub, Buffer.from(o.sig.slice(8), 'base64'));
    if (!ok) problems.push(`${at}: bad signature`);
    // the chunk list: the first line carries it, every later line changes it, and the root says whether that fits
    const changed = s.changes.some((c) => c.before !== c.after);
    try {
      if (n === 0) {
        if (s.op !== 'open' || s.path !== real || !Array.isArray(s.ids)) problems.push(`${at}: the first line must be an open line for ${real}`);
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
      for (const h of new Set(want)) if (typeof h === 'string' && !(h in text)) redacted.push({ line: n + 1, hash: h });
    }
    prev = o;
  });
  const last = prev;
  if (!last) { problems.push('ledger is empty or unreadable at the end'); return { ok: false, problems }; }
  const lastSigned = /** @type {LogLine} */ (last).signed;
  let buf = null;
  try { buf = readDocFile(real); } catch (e) { problems.push(`file unreadable: ${/** @type {Error} */ (e).message}`); }
  if (buf && `sha256:${sha(buf)}` !== lastSigned.file_after) problems.push('file on disk differs from last logged state (changed outside bareoffice)');
  if (buf && ids) {
    try {
      const { hs } = loadDocx(buf);
      const now = /** @type {import('./types.js').Chunk[]} */ (ids);
      if (hs.length !== now.length) problems.push(`file has ${hs.length} paragraphs, the ledger has ${now.length}`);
      else if (rootOf(now.map((x, k) => ({ id: x.id, h: hs[k] }))) !== lastSigned.root_after) problems.push('root recomputed from the file differs from last logged root_after');
    } catch (e) { problems.push(`file unreadable: ${/** @type {Error} */ (e).message}`); }
  }
  return { ok: problems.length === 0, problems, ...(redacted.length ? { redacted } : {}) };
}

/**
 * The ledger read back, with before/after texts from its text maps (null when redacted). One chunk, or the whole document.
 * @param {string} file absolute path
 * @param {string} [chunkId]
 */
export function history(file, chunkId) {
  const real = guardPath(file);
  const ledger = ledgerPath(real);
  if (!fs.existsSync(ledger)) throw new Error('no log for this file');
  const lines = readLines(ledger);
  return lines.map((l, k) => ({ o: l.signed, k })).map(({ o, k }) => ({
    seq: o.seq, ts: o.ts, actor: o.actor, op: o.op,
    changes: o.changes.filter((c) => !chunkId || c.chunk === chunkId).map((c) => ({
      ...c, before_text: findText([lines[k]], c.before), after_text: findText([lines[k]], c.after),
    })),
  })).filter((e) => !chunkId || e.changes.length);
}
