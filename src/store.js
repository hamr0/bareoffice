// The audit store. bareoffice writes exactly three kinds of file besides the document itself:
//   <home>/<absolute path of the document, mirrored>.jsonl   one signed hash-chained ledger per document
//   <home>/key (0600) and <home>/key.pub                      the operator's signing key
// plus, only while a write is in flight, <ledger>.lock (the write lock, see withLock) and key.lock (while the key is first made).
// Writers (open, edit, cite, key creation) take the lock; verify never writes: it waits for no lock and re-checks (readSettled). Nothing else: no index, no ID cache, no object folder, no repair log. (PRD section 3.)
import { generateKeyPairSync, createPrivateKey, createPublicKey, sign } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { sha } from './merkle.js';
import { storeHome, toSlash } from './guard.js';

/** The version of bareoffice that is running: every `open` line carries it (D43). package.json is read here only. */
export const VERSION = JSON.parse(fs.readFileSync(new URL('../package.json', import.meta.url), 'utf8')).version;

/** What `history` counts, in the order it is printed, with the words for one and for more. One edit is one op of `edit`. */
export const KINDS = { edits: ['edit', 'edits'], opens: ['open', 'opens'], quotes: ['quote', 'quotes'], outsideChanges: ['outside change', 'outside changes'] };
/** Which of KINDS a ledger line's op is. */
export const KIND = new Map([...['replace', 'insertAfter', 'insertBefore', 'delete', 'moveAfter', 'moveBefore'].map((op) => /** @type {[string, string]} */ ([op, 'edits'])), ['open', 'opens'], ['cite', 'quotes'], ['outside', 'outsideChanges']]);

const RENAME_WAIT_MS = 1000; // one wait for all the saves of one `edit`, from the first refused one. The write lock is held meanwhile: keep it below LOCK_WAIT_MS

/**
 * Write a file atomically: temp file next to it, then rename. A failure leaves no temp file behind.
 * The temp name is fixed, so open() can remove one a hard kill left behind.
 * @param {string} p
 * @param {string|Buffer} data
 * @param {number} mode
 * @param {{end: number, check: () => void}} retry `end`: when to give up (0 until the first refusal); `check` throws if `p` must no longer be replaced
 */
export function writeAtomic(p, data, mode, retry) {
  const tmp = tempName(p);
  try {
    fs.writeFileSync(tmp, data, { mode });
    // Windows refuses to replace a file that another process (a reader, a virus scanner) has open for a moment.
    // That process may be saving it, so it is checked again before each new try.
    for (;; sleep10(), retry.check()) {
      try { fs.renameSync(tmp, p); return; } catch (e) {
        if (process.platform !== 'win32' || !['EPERM', 'EACCES', 'EBUSY'].includes(/** @type {any} */ (e).code) || Date.now() >= (retry.end ||= Date.now() + RENAME_WAIT_MS)) throw e;
      }
    }
  } catch (e) {
    fs.rmSync(tmp, { force: true });
    throw e;
  }
}

/** @param {string} p */
export const tempName = (p) => `${p}.bareoffice.tmp`;

// ---------- signing key ----------
/** True when any ledger lives under `dir`: signed work exists, so a lost key must never be replaced. @param {string} dir */
function holdsLedgers(dir) {
  if (!fs.existsSync(dir)) return false;
  return fs.readdirSync(dir, { withFileTypes: true }).some((e) => (e.isDirectory() ? holdsLedgers(path.join(dir, e.name)) : e.name.endsWith('.jsonl')));
}

/**
 * The operator's ed25519 key. A first use in an empty store makes one; a store that already holds signed
 * work (key.pub or any ledger exists) NEVER gets a new key, because that would orphan every signed line.
 */
export function signingKey() {
  const kp = path.join(storeHome(), 'key');
  // key.pub is written last, so both existing means the key is whole; anything else goes through `key.lock`, so two first uses make one key
  if (!fs.existsSync(kp) || !fs.existsSync(`${kp}.pub`)) {
    withLock(kp, () => {
      if (!fs.existsSync(kp)) {
        if (fs.existsSync(`${kp}.pub`) || holdsLedgers(storeHome())) {
          throw new Error('signing key missing from an existing store: restore it, do not regenerate');
        }
        const k = generateKeyPairSync('ed25519');
        fs.writeFileSync(kp, k.privateKey.export({ type: 'pkcs8', format: 'pem' }), { mode: 0o600, flag: 'wx' });
      }
      // key.pub is derived, so a crash between the two writes above heals here
      if (!fs.existsSync(`${kp}.pub`)) fs.writeFileSync(`${kp}.pub`, createPublicKey(createPrivateKey(fs.readFileSync(kp))).export({ type: 'spki', format: 'pem' }), { flag: 'wx' });
    });
  }
  return createPrivateKey(fs.readFileSync(kp));
}

export function publicKey() {
  const f = path.join(storeHome(), 'key.pub');
  return fs.existsSync(f) ? createPublicKey(fs.readFileSync(f)) : null;
}

// ---------- the ledger ----------
/**
 * Where a document's ledger lives: its absolute path, mirrored under the store home. A Windows drive letter
 * becomes a folder (`C:/x/a.docx` -> `C/x/a.docx`), a UNC share goes under `UNC/`.
 * @param {string} real the guarded, resolved path of the document
 */
export function ledgerPath(real) {
  const p = toSlash(real);
  const win = /^([A-Za-z]):\/(.*)$/.exec(p);
  const unc = /^\/\/(.*)$/.exec(p);
  const rel = win ? `${win[1]}/${win[2]}` : unc ? `UNC/${unc[1]}` : p.replace(/^\/+/, '');
  return path.join(storeHome(), `${rel}.jsonl`);
}

/** The canonical form of the signed part: fixed key order, so a parse and re-stringify gives the same bytes. @param {import('./types.js').Signed} s */
export const canon = (s) => JSON.stringify(s);

/** What the next line's `prev` points at: the signed part and its signature, never the text. @param {import('./types.js').LogLine} l */
export const lineHash = (l) => `sha256:${sha(canon(l.signed) + l.sig)}`;

/** Text map for a ledger line: every string under its own hash. @param {string[]} texts */
export const textMap = (texts) => Object.fromEntries(texts.map((t) => [`sha256:${sha(t)}`, t]));

/**
 * The ledger's raw lines, and whether it ends in a torn (unterminated) line, i.e. a crash in the middle of an append.
 * @param {string} p
 */
export function readLedger(p) {
  const raw = fs.existsSync(p) ? fs.readFileSync(p, 'utf8') : '';
  const lines = raw.split('\n');
  const torn = lines.pop() ?? '';
  return { lines: lines.filter(Boolean), torn };
}

/**
 * Crash repair, run by open(). A torn tail that is a complete JSON line just lacks its newline: finish it
 * (verify still checks its signature). Any other tail is a half-written line: cut it off. What is lost is that
 * fragment only; its edit was never applied, because the file is replaced only after the line is complete.
 * @param {string} p
 */
export function repairTornTail(p) {
  const { torn } = readLedger(p);
  if (!torn) return;
  let whole = false;
  try { whole = typeof JSON.parse(torn).signed.seq === 'number'; } catch { /* debris */ }
  if (whole) fs.appendFileSync(p, '\n');
  else fs.truncateSync(p, fs.statSync(p).size - Buffer.byteLength(torn));
}

/**
 * The last line, parsed (null for an empty ledger). Throws when the tail is torn, or when it is not where the
 * caller thinks (`rootBefore` is not its root_after): the caller holds a stale handle.
 * @param {string} p @param {string} rootBefore
 * @returns {import('./types.js').LogLine|null}
 */
export function checkTail(p, rootBefore) {
  const { lines, torn } = readLedger(p);
  if (torn) throw new Error('ledger ends in a torn line: open the file again to repair it');
  const last = lines.length ? JSON.parse(lines[lines.length - 1]) : null;
  if (last && last.signed.root_after !== rootBefore) throw new Error('ledger moved on since this document was opened: open it again');
  return last;
}

const LOCK_WAIT_MS = 2000;
const LOCK_STALE_MS = 30000;

/** Is `pid` a running process? EPERM means it exists but is not ours. @param {number} pid */
function alive(pid) {
  try { process.kill(pid, 0); return true; } catch (e) { return /** @type {any} */ (e).code === 'EPERM'; }
}

/**
 * A lock is stale when its owner pid is dead on this machine. A live pid is never stolen, however old the lock: a slow
 * writer keeps its lock. A lock holding our own pid is stale: withLock is synchronous and not reentrant, so we never ask
 * while holding it. Only a lock with no readable pid is judged by age (older than LOCK_STALE_MS). Residual: a pid
 * reused by an unrelated process after a crash, or a lock from another machine's pid space, is not told apart; and two
 * waiters that both see the same stale lock can race on the takeover.
 * @param {string} lock
 */
function staleLock(lock) {
  try {
    const pid = Number(fs.readFileSync(lock, 'utf8'));
    if (Number.isInteger(pid) && pid > 0) return pid === process.pid || !alive(pid);
    return Date.now() - fs.statSync(lock).mtimeMs > LOCK_STALE_MS;
  } catch { return false; } // gone already: the next create attempt will tell
}

/** @type {(() => void)|null} */ let gate = null;
/**
 * Not public API. `fn` runs before every write of this thread, all of which go through withLock, and may throw to stop it:
 * how the MCP worker makes sure a call that was stopped never writes (D40).
 * @param {() => void} fn
 */
export function setWriteGate(fn) { gate = fn; }

/**
 * Run `fn` holding the ledger's exclusive write lock, `<ledger>.lock`, created with O_EXCL and holding our pid.
 * Two processes that opened the same document cannot both pass checkTail and append the same seq. A lock left by a
 * killed process is taken over (see staleLock). Waits up to LOCK_WAIT_MS, then throws 'ledger is busy'.
 * @template T
 * @param {string} p the ledger
 * @param {() => T} fn
 * @returns {T}
 */
export function withLock(p, fn) {
  gate?.(); // before anything is made: not the folder, not the lock file
  const lock = `${p}.lock`;
  fs.mkdirSync(path.dirname(p), { recursive: true, mode: 0o700 });
  const end = Date.now() + LOCK_WAIT_MS;
  for (;;) {
    try { fs.writeFileSync(lock, String(process.pid), { flag: 'wx', mode: 0o600 }); break; } catch (e) {
      if (/** @type {any} */ (e).code !== 'EEXIST') throw e;
      if (staleLock(lock)) { fs.rmSync(lock, { force: true }); continue; }
      if (Date.now() > end) throw busy(lock);
      sleep10();
    }
  }
  try { return fn(); } finally { fs.rmSync(lock, { force: true }); }
}

/** @param {string} lock */
const busy = (lock) => new Error(`ledger is busy: another process is writing this document, try again (if none is, delete ${lock})`);
const sleep10 = () => Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 10);
const ledgerStamp = (/** @type {string} */ p) => { try { const st = fs.statSync(p); return `${st.size}:${st.mtimeMs}`; } catch { return ''; } };

/**
 * Run the reads in `fn` without ever writing: wait until `<ledger>.lock` is absent (a stale one counts as absent and is
 * left alone), read, then confirm the lock is still absent and the ledger has not changed; otherwise read again. The
 * reader's counterpart to withLock: no lock file is created, so it works on a read-only store. Throws 'ledger is busy'
 * if it cannot settle within LOCK_WAIT_MS.
 * @template T
 * @param {string} p the ledger
 * @param {() => T} fn
 * @returns {T}
 */
export function readSettled(p, fn) {
  const lock = `${p}.lock`;
  const free = () => !fs.existsSync(lock) || staleLock(lock);
  const end = Date.now() + LOCK_WAIT_MS;
  for (;;) {
    if (free()) {
      const before = ledgerStamp(p);
      const out = fn();
      if (free() && ledgerStamp(p) === before) return out;
    }
    if (Date.now() > end) throw busy(lock);
    sleep10();
  }
}

/**
 * The only writer of ledger lines. Without `first` the line extends the chain; with it, the ledger must be empty
 * and the line becomes seq 0, carrying the document's path and its initial chunk list. The caller holds withLock.
 * @param {string} p the ledger
 * @param {{actor: string, op: string, changes: import('./types.js').Change[], text: Record<string,string>, rootBefore: string, rootAfter: string, fileAfter: string, quoteHash?: string, anchor?: string, first?: {path: string, ids: import('./types.js').Chunk[]}}} line
 */
export function appendLine(p, line) {
  const last = checkTail(p, line.rootBefore);
  if (!line.first !== !!last) throw new Error('internal error: a first line needs an empty ledger, any other line a non-empty one');
  /** @type {import('./types.js').Signed} */
  const signed = {
    seq: last ? last.signed.seq + 1 : 0,
    prev: last ? lineHash(last) : null,
    ts: new Date().toISOString(),
    actor: line.actor,
    op: line.op,
    changes: line.changes,
    root_before: line.rootBefore,
    root_after: line.rootAfter,
    file_after: line.fileAfter,
    ...(line.quoteHash ? { quote_hash: line.quoteHash } : {}),
    ...(line.anchor ? { anchor: line.anchor } : {}),
    ...(line.op === 'open' ? { version: VERSION } : {}),
    ...line.first,
  };
  const sig = `ed25519:${sign(null, Buffer.from(canon(signed)), signingKey()).toString('base64')}`;
  fs.mkdirSync(path.dirname(p), { recursive: true, mode: 0o700 });
  fs.appendFileSync(p, `${JSON.stringify({ signed, sig, text: line.text })}\n`, { mode: 0o600 });
}

/**
 * The text behind a hash, searched newest line first, or null (never stored, redacted, or an entry that no longer matches).
 * @param {import('./types.js').LogLine[]} lines @param {string|null} h `sha256:<hex>`
 */
export function findText(lines, h) {
  if (typeof h !== 'string') return null;
  for (let k = lines.length - 1; k >= 0; k -= 1) {
    const t = lines[k].text?.[h];
    if (typeof t === 'string' && `sha256:${sha(t)}` === h) return t;
  }
  return null;
}
