// The audit store: signing key, atomic writes, the signed hash-chained log, the objects folder.
// Layout (PRD section 3): <home>/key (0600), <home>/key.pub, <home>/paths.json,
// <home>/<doc-id>/<basename>.jsonl, <home>/<doc-id>/ids.json, <home>/<doc-id>/objects/<sha256>.
import { randomBytes, generateKeyPairSync, createPrivateKey, createPublicKey, sign } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { sha } from './merkle.js';
import { storeHome } from './guard.js';

/**
 * Write a file atomically: temp file next to it, then rename. A failure leaves no temp file behind.
 * @param {string} p
 * @param {string|Buffer} data
 * @param {number} [mode]
 */
export function writeAtomic(p, data, mode = 0o644) {
  const tmp = `${p}.${process.pid}.tmp`;
  try {
    fs.writeFileSync(tmp, data, { mode });
    fs.renameSync(tmp, p);
  } catch (e) {
    fs.rmSync(tmp, { force: true });
    throw e;
  }
}

/** @param {string} p @param {any} dflt */
export const readJson = (p, dflt) => (fs.existsSync(p) ? JSON.parse(fs.readFileSync(p, 'utf8')) : dflt);

// ---------- signing key ----------
/**
 * The operator's ed25519 key. A first use in an empty store makes one; a store that already holds signed
 * work (paths.json or key.pub exist) NEVER gets a new key, because that would orphan every signed line.
 */
export function signingKey() {
  const home = storeHome();
  const kp = path.join(home, 'key');
  if (!fs.existsSync(kp)) {
    if (fs.existsSync(path.join(home, 'paths.json')) || fs.existsSync(`${kp}.pub`)) {
      throw new Error('signing key missing from an existing store: restore it, do not regenerate');
    }
    fs.mkdirSync(home, { recursive: true, mode: 0o700 });
    const k = generateKeyPairSync('ed25519');
    fs.writeFileSync(kp, k.privateKey.export({ type: 'pkcs8', format: 'pem' }), { mode: 0o600, flag: 'wx' });
  }
  const key = createPrivateKey(fs.readFileSync(kp));
  // key.pub is derived, so a crash between the two writes above heals here
  if (!fs.existsSync(`${kp}.pub`)) fs.writeFileSync(`${kp}.pub`, createPublicKey(key).export({ type: 'spki', format: 'pem' }), { flag: 'wx' });
  return key;
}

export function publicKey() {
  const f = path.join(storeHome(), 'key.pub');
  return fs.existsSync(f) ? createPublicKey(fs.readFileSync(f)) : null;
}

// ---------- paths.json: real path -> doc-id ----------
const DOC_ID = /^[0-9a-f]{12}$/;
const pathsFile = () => path.join(storeHome(), 'paths.json');

/**
 * The store folder of a known document, or null. The id comes from paths.json, so it is checked before it joins a path.
 * @param {string} real
 */
export function docDir(real) {
  const id = readJson(pathsFile(), {})[real];
  if (id === undefined) return null;
  if (typeof id !== 'string' || !DOC_ID.test(id)) throw new Error('paths.json holds a bad document id');
  return path.join(storeHome(), id);
}

/** Give a document an ID, remember it, make its folder. @param {string} real */
export function registerDoc(real) {
  const map = readJson(pathsFile(), {});
  const id = randomBytes(6).toString('hex');
  fs.mkdirSync(path.join(storeHome(), id), { recursive: true });
  writeAtomic(pathsFile(), JSON.stringify({ ...map, [real]: id }));
  return path.join(storeHome(), id);
}

// ---------- objects: chunk text under its hash (deletable: the log only holds hashes) ----------
/** @param {string} dir @param {string[]} texts */
export function storeObjects(dir, texts) {
  fs.mkdirSync(path.join(dir, 'objects'), { recursive: true });
  for (const t of texts) {
    const f = path.join(dir, 'objects', sha(t));
    if (!fs.existsSync(f)) fs.writeFileSync(f, t);
  }
}

/** Text for a `sha256:<hex>` hash, or null (no hash, redacted, or not a well-formed hash). */
export function readObject(/** @type {string} */ dir, /** @type {string|null} */ h) {
  if (typeof h !== 'string' || !/^sha256:[0-9a-f]{64}$/.test(h)) return null;
  const f = path.join(dir, 'objects', h.slice(7));
  return fs.existsSync(f) ? fs.readFileSync(f, 'utf8') : null;
}

// ---------- the log ----------
/** @param {string} dir @param {string} file the document's path */
export const logFile = (dir, file) => path.join(dir, `${path.basename(file)}.jsonl`);

/**
 * The log's lines, and whether it ends in a torn (unterminated) line, i.e. a crash in the middle of an append.
 * @param {string} p
 */
export function readLog(p) {
  const raw = fs.existsSync(p) ? fs.readFileSync(p, 'utf8') : '';
  const lines = raw.split('\n');
  const torn = lines.pop() ?? '';
  return { lines: lines.filter(Boolean), torn };
}

/**
 * Crash repair for the log, run by open(). A torn tail that is a complete JSON line just lacks its newline: finish
 * it (verify still checks its signature). Any other tail is unsigned debris: move it to torn.log and cut it off.
 * @param {string} dir @param {string} p
 */
export function repairTornTail(dir, p) {
  const { torn } = readLog(p);
  if (!torn) return;
  let whole = false;
  try { whole = typeof JSON.parse(torn).seq === 'number'; } catch { /* debris */ }
  if (whole) { fs.appendFileSync(p, '\n'); return; }
  fs.appendFileSync(path.join(dir, 'torn.log'), `${torn}\n`);
  fs.truncateSync(p, fs.statSync(p).size - Buffer.byteLength(torn));
}

/**
 * The log's last raw line and its parsed form (both null for an empty log). Throws when the tail is torn, or when it is
 * not where the caller thinks (`rootBefore` is not its root_after): the caller holds a stale handle.
 * @param {string} dir @param {string} file the document's path @param {string} rootBefore
 */
export function checkTail(dir, file, rootBefore) {
  const { lines, torn } = readLog(logFile(dir, file));
  if (torn) throw new Error('log ends in a torn line: open the file again to repair it');
  const raw = lines.length ? lines[lines.length - 1] : null;
  const last = raw ? JSON.parse(raw) : null;
  if (last && last.root_after !== rootBefore) throw new Error('log moved on since this document was opened: open it again');
  return { raw, last };
}

/**
 * The only writer of log lines. Key order is fixed; the signature covers the line without `sig`.
 * @param {string} dir @param {string} file the document's path
 * @param {{actor: string, op: string, changes: import('./types.js').Change[], rootBefore: string, rootAfter: string, fileAfter: string}} line
 */
export function appendLine(dir, file, line) {
  const { raw, last } = checkTail(dir, file, line.rootBefore);
  const body = {
    seq: last ? last.seq + 1 : 1,
    prev: raw ? `sha256:${sha(raw)}` : null,
    ts: new Date().toISOString(),
    actor: line.actor,
    op: line.op,
    changes: line.changes,
    root_before: line.rootBefore,
    root_after: line.rootAfter,
    file_after: line.fileAfter,
  };
  const sig = sign(null, Buffer.from(JSON.stringify(body)), signingKey()).toString('base64');
  fs.appendFileSync(logFile(dir, file), `${JSON.stringify({ ...body, sig: `ed25519:${sig}` })}\n`);
}
