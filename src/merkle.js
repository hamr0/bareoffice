// RFC 6962 Merkle tree over a document's chunks. A leaf covers the chunk's ID AND its text hash, so the root
// also covers the IDs: editing the chunk list in the ledger by hand changes the root and is caught.
import { createHash } from 'node:crypto';

/** sha256 hex of a string or buffer. @param {string|Buffer} b */
export const sha = (b) => createHash('sha256').update(b).digest('hex');

/** @param {...Buffer} parts */
const H = (...parts) => createHash('sha256').update(Buffer.concat(parts)).digest();
/** @param {string} id @param {string} textHex */
const leafHash = (id, textHex) => H(Buffer.from([0]), Buffer.from(`${id}\n${textHex}`));
/** @param {Buffer} l @param {Buffer} r */
const nodeHash = (l, r) => H(Buffer.from([1]), l, r);
/** Largest power of 2 smaller than n. @param {number} n */
const split = (n) => { let k = 1; while (k * 2 < n) k *= 2; return k; };

/** @param {Buffer[]} leaves @returns {Buffer} */
function mth(leaves) {
  if (leaves.length === 0) return H();
  if (leaves.length === 1) return leaves[0];
  const k = split(leaves.length);
  return nodeHash(mth(leaves.slice(0, k)), mth(leaves.slice(k)));
}
/** @param {number} m @param {Buffer[]} leaves @returns {Buffer[]} */
function auditPath(m, leaves) {
  if (leaves.length <= 1) return [];
  const k = split(leaves.length);
  return m < k
    ? [...auditPath(m, leaves.slice(0, k)), mth(leaves.slice(k))]
    : [...auditPath(m - k, leaves.slice(k)), mth(leaves.slice(0, k))];
}

/** @param {{id: string, h: string}[]} chunks */
export const rootOf = (chunks) => `sha256:${mth(chunks.map((x) => leafHash(x.id, x.h))).toString('hex')}`;

/**
 * Inclusion proof for chunk `index`.
 * @param {{id: string, h: string}[]} chunks
 * @param {number} index
 * @returns {{doc_root: string, chunk: string, chunk_hash: string, index: number, size: number, proof: string[]}}
 */
export function proveChunk(chunks, index) {
  const leaves = chunks.map((x) => leafHash(x.id, x.h));
  return {
    doc_root: rootOf(chunks), chunk: chunks[index].id, chunk_hash: `sha256:${chunks[index].h}`, index, size: leaves.length,
    proof: auditPath(index, leaves).map((b) => b.toString('hex')),
  };
}

/**
 * Standalone inclusion check (RFC 9162 2.1.3.2). Needs only the citation; pass `text` to also bind the chunk text.
 * Never throws: a malformed citation is simply false.
 * @param {{doc_root: string, chunk: string, chunk_hash: string, index: number, size: number, proof: string[]}} c
 * @param {string} [text]
 */
export function checkCite(c, text) {
  try {
    if (text !== undefined && `sha256:${sha(text)}` !== c.chunk_hash) return false;
    if (!/^sha256:[0-9a-f]{64}$/.test(c.chunk_hash) || !Number.isInteger(c.index) || !Number.isInteger(c.size) || c.index < 0 || c.index >= c.size) return false;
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
  } catch {
    return false;
  }
}
