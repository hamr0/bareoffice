// bareoffice Module 0: docx chunks (paragraphs) with stable IDs, an RFC 6962 Merkle root, and a signed
// hash-chained JSONL log. Public API: open, edit, cite, checkCite, verify, history.
import { verify as edVerify } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { sha, rootOf, proveChunk, checkCite } from './merkle.js';
import { guardPath } from './guard.js';
import { entryData, replaceEntry } from './zip.js';
import { DOC_XML, loadDocx, paragraphs, replaceText, insertAfter, insertBefore, deleteParagraph } from './docx.js';
import { newId, diff, applyChanges } from './chunks.js';
import {
  writeAtomic, readJson, publicKey, signingKey, docDir, registerDoc, storeObjects, readObject,
  logFile, readLog, repairTornTail, appendLine, checkTail,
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

/**
 * Bring ids.json in line with the log's last line, or refuse. WRITE ORDER (Q9, intent first): every change
 * appends its signed log line BEFORE the file is replaced, and ids.json is written last. So a crash can leave
 * exactly one lag, and the log tells us which: ids.json is accepted only if
 *   (a) its root is the last line's root_after (nothing lagged), or
 *   (b) its root is the last line's root_before AND applying that line's own changes to it gives exactly
 *       root_after (an interrupted write: the signed line fully determines the result).
 * Anything else is a hand-edited or corrupt ids.json and is refused. A tamper cannot hide as a crash: it would
 * have to equal a previous signed state, and then (b) rebuilds the right state from the signed line anyway,
 * so the attacker gains nothing. The file is never part of this check: a file that differs from the last
 * line's file_after is handled separately as an `outside` change.
 * @param {string} dir
 * @param {import('./types.js').Chunk[]} ids
 * @param {LogLine} last
 */
function reconcileIds(dir, ids, last) {
  const root = rootOf(ids);
  if (root === last.root_after) return ids;
  if (last.changes.length && root === last.root_before) {
    try {
      const next = applyChanges(ids, last.changes);
      if (rootOf(next) === last.root_after) {
        writeAtomic(path.join(dir, 'ids.json'), JSON.stringify(next));
        return next;
      }
    } catch { /* does not fit: fall through to the refusal */ }
  }
  throw new Error('ids.json does not match the log: run verify');
}

/**
 * Open a docx: assign IDs on first sight, log an `outside` line if the file changed behind our back, then log `open`.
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
  const fileHash = sha(buf);
  let dir = docDir(real);
  if (dir) repairTornTail(dir, logFile(dir, real));
  const lines = dir ? readLog(logFile(dir, real)).lines : [];
  /** @type {Doc} */
  const doc = { path: real, dir: dir ?? '', fileHash, ids: [], readOnly };
  if (!lines.length) {
    // A document with no log line is not initialised yet (a crash before the first line leaves only a spare ids.json).
    dir ??= registerDoc(real);
    doc.dir = dir;
    doc.ids = hs.map((h) => ({ id: newId(), h }));
    storeObjects(dir, paras.map((p) => p.text));
    writeAtomic(path.join(dir, 'ids.json'), JSON.stringify(doc.ids));
  } else {
    const dirNow = /** @type {string} */ (dir);
    const last = JSON.parse(lines[lines.length - 1]);
    const known = readJson(path.join(dirNow, 'ids.json'), null);
    if (!known) throw new Error('ids.json is missing: run verify');
    doc.ids = reconcileIds(dirNow, known, last);
    if (`sha256:${fileHash}` !== last.file_after) {
      const changes = diff(doc.ids, hs);
      const ids = applyChanges(doc.ids, changes);
      if (ids.length !== hs.length || ids.some((x, k) => x.h !== hs[k])) throw new Error('internal error: outside diff does not match the file');
      storeObjects(dirNow, paras.map((p) => p.text));
      appendLine(dirNow, real, { actor: 'unknown', op: 'outside', changes, rootBefore: rootOf(doc.ids), rootAfter: rootOf(ids), fileAfter: `sha256:${fileHash}` });
      writeAtomic(path.join(dirNow, 'ids.json'), JSON.stringify(ids));
      doc.ids = ids;
    }
  }
  const root = rootOf(doc.ids);
  appendLine(doc.dir, real, { actor, op: 'open', changes: [], rootBefore: root, rootAfter: root, fileAfter: `sha256:${fileHash}` });
  return doc;
}

/** The file must still be what open() saw. The path is checked again: a link may have been swapped in since. */
function assertFresh(/** @type {Doc} */ doc) {
  const buf = readDocFile(guardPath(doc.path));
  if (sha(buf) !== doc.fileHash) throw new Error('file changed since open: open it again');
  return buf;
}

/**
 * Edit one chunk in place. Write order is intent first (see reconcileIds): objects, signed log line, file, ids.json.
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
  const old = (/** @type {number} */ i) => `sha256:${doc.ids[i].h}`;
  if (op.op === 'replace') {
    const i = at(op.chunk);
    next = replaceText(xml, paras[i], op.text);
    change = { chunk: op.chunk, addr: `p:${i + 1}`, before: old(i), after: `sha256:${sha(op.text)}` };
  } else if (op.op === 'insertAfter' || op.op === 'insertBefore') {
    const i = at(op.chunk);
    next = (op.op === 'insertAfter' ? insertAfter : insertBefore)(xml, paras[i], op.text);
    change = { chunk: newId(), addr: `p:${(op.op === 'insertAfter' ? i + 1 : i) + 1}`, before: null, after: `sha256:${sha(op.text)}` };
  } else if (op.op === 'delete') {
    const i = at(op.chunk);
    next = deleteParagraph(xml, paras[i]);
    change = { chunk: op.chunk, addr: `p:${i + 1}`, before: old(i), after: null };
  } else throw new Error(`unknown op: ${/** @type {any} */ (op).op}`);
  if (next === xml) throw new Error('edit changes nothing');
  const ids = applyChanges(doc.ids, [change]);
  // Safety net: the edited file must parse to exactly the chunk list we are about to log.
  const after = paragraphs(next).map((p) => sha(p.text));
  if (after.length !== ids.length || after.some((h, k) => h !== ids[k].h)) throw new Error('edit would not apply cleanly: refused');
  const out = replaceEntry(zip, DOC_XML, Buffer.from(next, 'utf8'));
  const rootBefore = rootOf(doc.ids);
  checkTail(doc.dir, doc.path, rootBefore); // refuse a stale handle before anything is written
  if ('text' in op) storeObjects(doc.dir, [op.text]);
  appendLine(doc.dir, doc.path, { actor, op: op.op, changes: [change], rootBefore, rootAfter: rootOf(ids), fileAfter: `sha256:${sha(out)}` });
  try {
    writeAtomic(doc.path, out, fs.statSync(doc.path).mode & 0o777);
  } catch (e) {
    throw new Error(`edit is logged but the file could not be written (${/** @type {Error} */ (e).message}): open the file again`);
  }
  doc.ids = ids;
  doc.fileHash = sha(out);
  try {
    writeAtomic(path.join(doc.dir, 'ids.json'), JSON.stringify(ids));
  } catch (e) {
    throw new Error(`edit is applied and logged but ids.json could not be written (${/** @type {Error} */ (e).message}): the next write or open heals it`);
  }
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
  assertFresh(doc);
  const index = doc.ids.findIndex((x) => x.id === chunkId);
  if (index < 0) throw new Error(`no such chunk: ${chunkId}`);
  const proof = proveChunk(doc.ids, index);
  appendLine(doc.dir, doc.path, {
    actor, op: 'cite', changes: [{ chunk: chunkId, addr: `p:${index + 1}`, before: proof.chunk_hash, after: proof.chunk_hash }],
    rootBefore: proof.doc_root, rootAfter: proof.doc_root, fileAfter: `sha256:${doc.fileHash}`,
  });
  return proof;
}

/**
 * Replay the log and the file. Reads only; never throws on a damaged document, it reports.
 * @param {string} file absolute path
 * @returns {{ok: boolean, problems: string[]}}
 */
export function verify(file) {
  /** @type {string[]} */ const problems = [];
  const real = guardPath(file);
  const dir = docDir(real);
  if (!dir) return { ok: false, problems: ['no log for this file'] };
  const { lines, torn } = readLog(logFile(dir, real));
  if (torn) problems.push('log ends in a torn line (interrupted append): open the file again to repair it');
  const pub = publicKey();
  if (!pub) problems.push('key.pub missing');
  /** @type {LogLine|null} */ let prev = null; let prevRaw = null;
  lines.forEach((raw, n) => {
    let o;
    try { o = JSON.parse(raw); } catch { problems.push(`line ${n + 1}: not valid JSON`); prev = null; prevRaw = raw; return; }
    if (o.seq !== n + 1) problems.push(`line ${n + 1}: seq is ${o.seq}, expected ${n + 1} (line missing or reordered)`);
    const wantPrev = prevRaw === null ? null : `sha256:${sha(prevRaw)}`;
    if (o.prev !== wantPrev) problems.push(`line ${n + 1}: prev hash does not match the line before (chain broken)`);
    if (prev && o.root_before !== prev.root_after) problems.push(`line ${n + 1}: root_before is not the previous root_after`);
    const { sig, ...body } = o;
    const ok = pub && typeof sig === 'string' && sig.startsWith('ed25519:')
      && edVerify(null, Buffer.from(JSON.stringify(body)), pub, Buffer.from(sig.slice(8), 'base64'));
    if (!ok) problems.push(`line ${n + 1}: bad signature`);
    prev = o; prevRaw = raw;
  });
  const last = /** @type {LogLine|null} */ (prev);
  if (!last) { problems.push('log is empty or unreadable at the end'); return { ok: false, problems }; }
  let buf = null;
  try { buf = readDocFile(real); } catch (e) { problems.push(`file unreadable: ${/** @type {Error} */ (e).message}`); }
  if (buf && `sha256:${sha(buf)}` !== last.file_after) problems.push('file on disk differs from last logged state (changed outside bareoffice)');
  const ids = readJson(path.join(dir, 'ids.json'), []);
  const idsRoot = rootOf(ids);
  if (idsRoot !== last.root_after) {
    // An interrupted write (ids.json one line behind) and a hand-edited ids.json are told apart, see reconcileIds.
    let lag = false;
    try { lag = !!last.changes.length && idsRoot === last.root_before && rootOf(applyChanges(ids, last.changes)) === last.root_after; } catch { /* not a lag */ }
    problems.push(lag
      ? 'ids.json is one log line behind (interrupted write): open the file again to heal it'
      : 'ids.json root differs from last logged root_after');
  }
  if (buf) {
    try {
      const { hs } = loadDocx(buf);
      if (hs.length !== ids.length) problems.push(`file has ${hs.length} paragraphs, ids.json has ${ids.length}`);
      else if (rootOf(ids.map((/** @type {import('./types.js').Chunk} */ x, /** @type {number} */ k) => ({ id: x.id, h: hs[k] }))) !== last.root_after) problems.push('root recomputed from the file differs from last logged root_after');
    } catch (e) { problems.push(`file unreadable: ${/** @type {Error} */ (e).message}`); }
  }
  return { ok: problems.length === 0, problems };
}

/**
 * The log read back, with before/after texts from objects/ (null when redacted). One chunk, or the whole document.
 * @param {string} file absolute path
 * @param {string} [chunkId]
 */
export function history(file, chunkId) {
  const real = guardPath(file);
  const dir = docDir(real);
  if (!dir) throw new Error('no log for this file');
  return readLog(logFile(dir, real)).lines.map((l) => /** @type {LogLine} */ (JSON.parse(l))).map((o) => ({
    seq: o.seq, ts: o.ts, actor: o.actor, op: o.op,
    changes: o.changes.filter((c) => !chunkId || c.chunk === chunkId).map((c) => ({
      ...c, before_text: readObject(dir, c.before), after_text: readObject(dir, c.after),
    })),
  })).filter((e) => !chunkId || e.changes.length);
}
