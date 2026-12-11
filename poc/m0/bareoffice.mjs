// bareoffice Module 0 POC: docx chunks + stable IDs + Merkle root + signed hash-chained JSONL log.
// Zero deps. Store layout: see docs/product/prd.md section 3.
import { createHash, randomBytes, generateKeyPairSync, createPrivateKey, createPublicKey, sign, verify as edVerify } from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { readZip, entryData, replaceEntry } from './zip.mjs';
import { paragraphs, replaceText, insertAfter, insertBefore, deleteParagraph } from './docx.mjs';

const DOC_XML = 'word/document.xml';
const sha = (b) => createHash('sha256').update(b).digest('hex');
const home = () => process.env.BAREOFFICE_HOME || path.join(os.homedir(), '.bareoffice');
const readJson = (p, dflt) => (fs.existsSync(p) ? JSON.parse(fs.readFileSync(p, 'utf8')) : dflt);

function writeAtomic(p, data, mode = 0o644) {
  const tmp = `${p}.${process.pid}.tmp`;
  fs.writeFileSync(tmp, data, { mode });
  fs.renameSync(tmp, p);
}

// ---------- Merkle tree (RFC 6962) ----------
const H = (...parts) => createHash('sha256').update(Buffer.concat(parts)).digest();
const leafHash = (id, textHex) => H(Buffer.from([0]), Buffer.from(`${id}\n${textHex}`));
const nodeHash = (l, r) => H(Buffer.from([1]), l, r);
const split = (n) => { let k = 1; while (k * 2 < n) k *= 2; return k; }; // largest power of 2 < n

function mth(leaves) {
  if (leaves.length === 0) return H();
  if (leaves.length === 1) return leaves[0];
  const k = split(leaves.length);
  return nodeHash(mth(leaves.slice(0, k)), mth(leaves.slice(k)));
}
function auditPath(m, leaves) {
  if (leaves.length <= 1) return [];
  const k = split(leaves.length);
  return m < k
    ? [...auditPath(m, leaves.slice(0, k)), mth(leaves.slice(k))]
    : [...auditPath(m - k, leaves.slice(k)), mth(leaves.slice(0, k))];
}
const rootOf = (ids) => `sha256:${mth(ids.map((x) => leafHash(x.id, x.h))).toString('hex')}`;

/** Standalone inclusion check (RFC 9162 2.1.3.2). Needs only the cite; pass `text` to also bind the chunk text. */
export function checkCite(c, text) {
  if (text !== undefined && `sha256:${sha(text)}` !== c.chunk_hash) return false;
  let r = leafHash(c.chunk, c.chunk_hash.slice(7));
  let fn = c.index; let sn = c.size - 1;
  for (const p of c.proof.map((x) => Buffer.from(x, 'hex'))) {
    if (sn === 0) return false;
    if ((fn & 1) || fn === sn) {
      r = nodeHash(p, r);
      if (!(fn & 1)) while (!(fn & 1) && fn !== 0) { fn >>= 1; sn >>= 1; }
    } else r = nodeHash(r, p);
    fn >>= 1; sn >>= 1;
  }
  return sn === 0 && `sha256:${r.toString('hex')}` === c.doc_root;
}

// ---------- signing key ----------
function privateKey() {
  const kp = path.join(home(), 'key');
  if (!fs.existsSync(kp)) {
    // A used store (it has paths.json) must never mint a new key: that would overwrite key.pub and orphan every signed line.
    if (fs.existsSync(path.join(home(), 'paths.json'))) throw new Error('signing key missing from an existing store: restore it, do not regenerate');
    fs.mkdirSync(home(), { recursive: true });
    const k = generateKeyPairSync('ed25519');
    fs.writeFileSync(kp, k.privateKey.export({ type: 'pkcs8', format: 'pem' }), { mode: 0o600 });
    fs.writeFileSync(`${kp}.pub`, k.publicKey.export({ type: 'spki', format: 'pem' }));
  }
  return createPrivateKey(fs.readFileSync(kp));
}

// ---------- log ----------
const logFile = (doc) => path.join(doc.dir, `${path.basename(doc.path)}.jsonl`);
const readLines = (p) => (fs.existsSync(p) ? fs.readFileSync(p, 'utf8').split('\n').filter(Boolean) : []);

/** The only writer of log lines. Key order is fixed; the signature covers the line without `sig`. */
function appendLine(doc, actor, op, changes, rootBefore, rootAfter, fileAfter) {
  const lines = readLines(logFile(doc));
  const last = lines.length ? JSON.parse(lines[lines.length - 1]) : null;
  const body = {
    seq: last ? last.seq + 1 : 1,
    prev: last ? `sha256:${sha(lines[lines.length - 1])}` : null,
    ts: new Date().toISOString(),
    actor,
    op,
    changes,
    root_before: rootBefore,
    root_after: rootAfter,
    file_after: `sha256:${fileAfter}`,
  };
  const sig = sign(null, Buffer.from(JSON.stringify(body)), privateKey()).toString('base64');
  fs.appendFileSync(logFile(doc), `${JSON.stringify({ ...body, sig: `ed25519:${sig}` })}\n`);
}

// ---------- chunks ----------
const newId = () => `p${randomBytes(4).toString('hex')}`;

function loadDocx(buf) {
  const zip = readZip(buf);
  const entry = zip.entries.find((e) => e.name === DOC_XML);
  if (!entry) throw new Error(`not a docx: no ${DOC_XML}`);
  const xml = entryData(entry).toString('utf8');
  const paras = paragraphs(xml);
  return { zip, xml, paras, hs: paras.map((p) => sha(p.text)) };
}

function storeObjects(doc, texts) {
  const dir = path.join(doc.dir, 'objects');
  fs.mkdirSync(dir, { recursive: true });
  for (const t of texts) {
    const f = path.join(dir, sha(t));
    if (!fs.existsSync(f)) fs.writeFileSync(f, t);
  }
}
const readObject = (doc, h) => {
  const f = path.join(doc.dir, 'objects', h.slice(7));
  return h && fs.existsSync(f) ? fs.readFileSync(f, 'utf8') : null;
};

/** Longest common subsequence of two hash lists, as matched [i, j] pairs. Too big a table: no matches (all positional). */
function lcs(a, b) {
  const w = b.length + 1;
  if ((a.length + 1) * w > 4e7) return [];
  const t = new Uint32Array((a.length + 1) * w);
  for (let i = a.length - 1; i >= 0; i -= 1) {
    for (let j = b.length - 1; j >= 0; j -= 1) {
      t[i * w + j] = a[i] === b[j] ? t[(i + 1) * w + j + 1] + 1 : Math.max(t[(i + 1) * w + j], t[i * w + j + 1]);
    }
  }
  const out = [];
  for (let i = 0, j = 0; i < a.length && j < b.length;) {
    if (a[i] === b[j]) { out.push([i, j]); i += 1; j += 1; } else if (t[(i + 1) * w + j] >= t[i * w + j + 1]) i += 1; else j += 1;
  }
  return out;
}

/** Old [{id,h}] vs new hash list -> new ids (matched chunks keep their ID) + the change list. */
function diff(old, hs) {
  let pre = 0;
  while (pre < old.length && pre < hs.length && old[pre].h === hs[pre]) pre += 1;
  let suf = 0;
  while (suf < old.length - pre && suf < hs.length - pre && old[old.length - 1 - suf].h === hs[hs.length - 1 - suf]) suf += 1;
  const A = old.slice(pre, old.length - suf);
  const B = hs.slice(pre, hs.length - suf);
  const ids = old.slice(0, pre);
  const changes = [];
  let i = 0; let j = 0;
  for (const [mi, mj] of [...lcs(A.map((x) => x.h), B), [A.length, B.length]]) {
    const dels = A.slice(i, mi); const ins = B.slice(j, mj);
    const k = Math.min(dels.length, ins.length);
    for (let t = 0; t < k; t += 1) { // unmatched pairs, positionally: a replace that keeps the old ID
      ids.push({ id: dels[t].id, h: ins[t] });
      changes.push({ chunk: dels[t].id, addr: `p:${ids.length}`, before: `sha256:${dels[t].h}`, after: `sha256:${ins[t]}` });
    }
    for (let t = k; t < dels.length; t += 1) {
      changes.push({ chunk: dels[t].id, addr: `p:${pre + i + t + 1}`, before: `sha256:${dels[t].h}`, after: null });
    }
    for (let t = k; t < ins.length; t += 1) {
      ids.push({ id: newId(), h: ins[t] });
      changes.push({ chunk: ids[ids.length - 1].id, addr: `p:${ids.length}`, before: null, after: `sha256:${ins[t]}` });
    }
    if (mi < A.length) ids.push(A[mi]);
    i = mi + 1; j = mj + 1;
  }
  return { ids: [...ids, ...old.slice(old.length - suf)], changes };
}

// ---------- public API ----------
/** Open a docx: assign IDs on first sight, log an `outside` line if the file changed behind our back, then log `open`. */
export function open(file, actor) {
  const real = fs.realpathSync(file);
  const buf = fs.readFileSync(real);
  const { paras, hs } = loadDocx(buf);
  privateKey(); // after parsing (a bad file creates nothing), before any write (a missing key fails here, not mid-edit)
  const pathsFile = path.join(home(), 'paths.json');
  const map = readJson(pathsFile, {});
  const fresh = !map[real];
  const id = map[real] ?? randomBytes(6).toString('hex');
  const doc = { path: real, dir: path.join(home(), id), fileHash: sha(buf) };
  fs.mkdirSync(doc.dir, { recursive: true });
  const texts = paras.map((p) => p.text);
  if (fresh) {
    doc.ids = hs.map((h) => ({ id: newId(), h }));
    storeObjects(doc, texts);
    writeAtomic(path.join(doc.dir, 'ids.json'), JSON.stringify(doc.ids));
    fs.mkdirSync(home(), { recursive: true });
    writeAtomic(pathsFile, JSON.stringify({ ...map, [real]: id }));
  } else {
    doc.ids = readJson(path.join(doc.dir, 'ids.json'));
    const lines = readLines(logFile(doc));
    const last = JSON.parse(lines[lines.length - 1]);
    if (rootOf(doc.ids) !== last.root_after) throw new Error('ids.json does not match the log: run verify');
    if (`sha256:${doc.fileHash}` !== last.file_after) {
      const { ids, changes } = diff(doc.ids, hs);
      storeObjects(doc, texts);
      writeAtomic(path.join(doc.dir, 'ids.json'), JSON.stringify(ids));
      appendLine(doc, 'unknown', 'outside', changes, last.root_after, rootOf(ids), doc.fileHash);
      doc.ids = ids;
    }
  }
  const root = rootOf(doc.ids);
  appendLine(doc, actor, 'open', [], root, root, doc.fileHash);
  return doc;
}

function assertFresh(doc) {
  const buf = fs.readFileSync(doc.path);
  if (sha(buf) !== doc.fileHash) throw new Error('file changed since open: open it again');
  return buf;
}

/** op: {op:'replace', chunk, text} | {op:'insert', after|before: chunkId, text} | {op:'delete', chunk} */
export function edit(doc, op, actor) {
  privateKey(); // fail before the file is written, not after
  const buf = assertFresh(doc);
  const { zip, xml, paras } = loadDocx(buf);
  const at = (cid) => {
    const i = doc.ids.findIndex((x) => x.id === cid);
    if (i < 0) throw new Error(`no such chunk: ${cid}`);
    return i;
  };
  const ids = doc.ids.map((x) => ({ ...x }));
  let next; let change;
  if (op.op === 'replace') {
    const i = at(op.chunk);
    next = replaceText(xml, paras[i], op.text);
    ids[i].h = sha(op.text);
    change = { chunk: op.chunk, addr: `p:${i + 1}`, before: `sha256:${doc.ids[i].h}`, after: `sha256:${ids[i].h}` };
  } else if (op.op === 'insert') {
    const i = at(op.after ?? op.before);
    const pos = op.after ? i + 1 : i;
    next = (op.after ? insertAfter : insertBefore)(xml, paras[i], op.text);
    ids.splice(pos, 0, { id: newId(), h: sha(op.text) });
    change = { chunk: ids[pos].id, addr: `p:${pos + 1}`, before: null, after: `sha256:${ids[pos].h}` };
  } else if (op.op === 'delete') {
    const i = at(op.chunk);
    next = deleteParagraph(xml, paras[i]);
    ids.splice(i, 1);
    change = { chunk: op.chunk, addr: `p:${i + 1}`, before: `sha256:${doc.ids[i].h}`, after: null };
  } else throw new Error(`unknown op: ${op.op}`);
  if (next === xml) throw new Error('edit changes nothing');
  // Safety net: the edited file must parse to exactly the chunk list we are about to log.
  const after = paragraphs(next).map((p) => sha(p.text));
  if (after.length !== ids.length || after.some((h, k) => h !== ids[k].h)) throw new Error('edit would not apply cleanly: refused');
  const out = replaceEntry(zip, DOC_XML, Buffer.from(next, 'utf8'));
  if (op.text !== undefined) storeObjects(doc, [op.text]);
  writeAtomic(doc.path, out, fs.statSync(doc.path).mode & 0o777);
  writeAtomic(path.join(doc.dir, 'ids.json'), JSON.stringify(ids));
  const rootBefore = rootOf(doc.ids);
  doc.ids = ids;
  doc.fileHash = sha(out);
  appendLine(doc, actor, op.op, [change], rootBefore, rootOf(ids), doc.fileHash);
}

/** Inclusion proof for one chunk against the document root. Logged as a `cite` line (before == after: nothing changed). */
export function cite(doc, chunkId, actor) {
  assertFresh(doc);
  const index = doc.ids.findIndex((x) => x.id === chunkId);
  if (index < 0) throw new Error(`no such chunk: ${chunkId}`);
  const leaves = doc.ids.map((x) => leafHash(x.id, x.h));
  const root = rootOf(doc.ids);
  const h = `sha256:${doc.ids[index].h}`;
  appendLine(doc, actor, 'cite', [{ chunk: chunkId, addr: `p:${index + 1}`, before: h, after: h }], root, root, doc.fileHash);
  return {
    doc_root: root, chunk: chunkId, chunk_hash: h, index, size: leaves.length,
    proof: auditPath(index, leaves).map((b) => b.toString('hex')),
  };
}

/** Replay the log and the file. Returns {ok, problems[]}. */
export function verify(file) {
  const problems = [];
  const real = fs.realpathSync(file);
  const id = readJson(path.join(home(), 'paths.json'), {})[real];
  if (!id) return { ok: false, problems: ['no log for this file'] };
  const doc = { path: real, dir: path.join(home(), id) };
  const lines = readLines(logFile(doc));
  const pubFile = path.join(home(), 'key.pub');
  const pub = fs.existsSync(pubFile) ? createPublicKey(fs.readFileSync(pubFile)) : null;
  if (!pub) problems.push('key.pub missing');
  let prev = null; let prevRaw = null;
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
  if (!prev) { problems.push('log is empty or unreadable at the end'); return { ok: false, problems }; }
  const buf = fs.readFileSync(real);
  if (`sha256:${sha(buf)}` !== prev.file_after) problems.push('file on disk differs from last logged state (changed outside bareoffice)');
  const ids = readJson(path.join(doc.dir, 'ids.json'), []);
  if (rootOf(ids) !== prev.root_after) problems.push('ids.json root differs from last logged root_after');
  try {
    const { hs } = loadDocx(buf);
    if (hs.length !== ids.length) problems.push(`file has ${hs.length} paragraphs, ids.json has ${ids.length}`);
    else if (rootOf(ids.map((x, k) => ({ id: x.id, h: hs[k] }))) !== prev.root_after) problems.push('root recomputed from the file differs from last logged root_after');
  } catch (e) { problems.push(`file unreadable: ${e.message}`); }
  return { ok: problems.length === 0, problems };
}

/** The log read back, with before/after texts from objects/ (null when redacted). One chunk, or the whole document. */
export function history(file, chunkId) {
  const real = fs.realpathSync(file);
  const id = readJson(path.join(home(), 'paths.json'), {})[real];
  if (!id) throw new Error('no log for this file');
  const doc = { path: real, dir: path.join(home(), id) };
  return readLines(logFile(doc)).map((l) => JSON.parse(l)).map((o) => ({
    seq: o.seq, ts: o.ts, actor: o.actor, op: o.op,
    changes: o.changes.filter((c) => !chunkId || c.chunk === chunkId).map((c) => ({
      ...c, before_text: c.before && readObject(doc, c.before), after_text: c.after && readObject(doc, c.after),
    })),
  })).filter((e) => !chunkId || e.changes.length);
}
