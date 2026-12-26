// Chunk bookkeeping: stable IDs, the diff that matches an outside-edited file to the IDs we already know,
// and applyChanges, the ONE function that turns a list of changes into a new ID list (edits, outside lines,
// and crash recovery all go through it).
import { randomBytes } from 'node:crypto';

export const newId = () => `p${randomBytes(4).toString('hex')}`;

/**
 * Apply logged changes to an ID list. Removals and replacements go by chunk ID and must match the `before`
 * hash; creations go in at their `addr` position, lowest first, so each lands where it did in the new list.
 * Throws when the changes do not fit the list.
 * @param {import('./types.js').Chunk[]} ids
 * @param {import('./types.js').Change[]} changes
 * @returns {import('./types.js').Chunk[]}
 */
export function applyChanges(ids, changes) {
  let out = ids.map((x) => ({ ...x }));
  const misfit = (/** @type {string} */ why) => new Error(`changes do not fit the chunk list: ${why}`);
  const hex = (/** @type {string|null} */ h) => (h ? h.slice(7) : null);
  const created = [];
  for (const c of changes) {
    if (c.before === null) { created.push(c); continue; }
    const at = out.findIndex((x) => x.id === c.chunk);
    if (at < 0 || out[at].h !== hex(c.before)) throw misfit(c.chunk);
    if (c.after === null) out = out.filter((_, k) => k !== at);
    else out[at].h = /** @type {string} */ (hex(c.after));
  }
  const pos = (/** @type {import('./types.js').Change} */ c) => Number(c.addr.slice(2)) - 1;
  for (const c of created.sort((a, b) => pos(a) - pos(b))) {
    if (c.after === null || out.some((x) => x.id === c.chunk) || !(pos(c) >= 0 && pos(c) <= out.length)) throw misfit(c.chunk);
    out.splice(pos(c), 0, { id: c.chunk, h: /** @type {string} */ (hex(c.after)) });
  }
  return out;
}

/**
 * The chunk list a ledger describes: its first line's list, then every line's changes. Throws when a line does not fit.
 * @param {import('./types.js').LogLine[]} lines
 * @returns {import('./types.js').Chunk[]}
 */
export function replay(lines) {
  let ids = /** @type {import('./types.js').Chunk[]} */ (lines[0].signed.ids).map((x) => ({ id: x.id, h: x.h }));
  for (const l of lines.slice(1)) if (l.signed.changes.length) ids = applyChanges(ids, l.signed.changes);
  return ids;
}

/**
 * Longest common subsequence of two string lists, as matched [i, j] pairs: the earliest of `b` on a tie. With `weight`
 * (one whole number for each of `a`), the common subsequence of the greatest total weight. Too big a table: no matches.
 */
export function lcs(/** @type {string[]} */ a, /** @type {string[]} */ b, /** @type {number[]|undefined} */ weight = undefined) {
  const w = b.length + 1;
  if ((a.length + 1) * w > 4e7) return [];
  const t = new Uint32Array((a.length + 1) * w);
  for (let i = a.length - 1; i >= 0; i -= 1) {
    for (let j = b.length - 1; j >= 0; j -= 1) {
      const skip = Math.max(t[(i + 1) * w + j], t[i * w + j + 1]);
      t[i * w + j] = a[i] === b[j] ? Math.max(skip, t[(i + 1) * w + j + 1] + (weight ? weight[i] : 1)) : skip;
    }
  }
  /** @type {[number, number][]} */ const out = [];
  for (let i = 0, j = 0; i < a.length && j < b.length;) {
    if (a[i] === b[j] && t[i * w + j] === t[(i + 1) * w + j + 1] + (weight ? weight[i] : 1)) { out.push([i, j]); i += 1; j += 1; } else if (t[(i + 1) * w + j] >= t[i * w + j + 1]) i += 1; else j += 1;
  }
  return out;
}

/**
 * What changed between the known chunks and the paragraphs now in the file. Matched chunks keep their ID; an
 * unmatched pair is a replace that keeps the old ID; the rest are removals and creations with fresh IDs.
 * @param {import('./types.js').Chunk[]} old
 * @param {string[]} hs text hashes of the paragraphs now in the file
 * @returns {import('./types.js').Change[]}
 */
export function diff(old, hs) {
  let pre = 0;
  while (pre < old.length && pre < hs.length && old[pre].h === hs[pre]) pre += 1;
  let suf = 0;
  while (suf < old.length - pre && suf < hs.length - pre && old[old.length - 1 - suf].h === hs[hs.length - 1 - suf]) suf += 1;
  const A = old.slice(pre, old.length - suf);
  const B = hs.slice(pre, hs.length - suf);
  let len = pre; // length of the new list so far
  /** @type {import('./types.js').Change[]} */ const changes = [];
  let i = 0; let j = 0;
  for (const [mi, mj] of [...lcs(A.map((x) => x.h), B), [A.length, B.length]]) {
    const dels = A.slice(i, mi); const ins = B.slice(j, mj);
    const k = Math.min(dels.length, ins.length);
    for (let t = 0; t < k; t += 1) {
      len += 1;
      changes.push({ chunk: dels[t].id, addr: `p:${len}`, before: `sha256:${dels[t].h}`, after: `sha256:${ins[t]}` });
    }
    for (let t = k; t < dels.length; t += 1) {
      changes.push({ chunk: dels[t].id, addr: `p:${pre + i + t + 1}`, before: `sha256:${dels[t].h}`, after: null });
    }
    for (let t = k; t < ins.length; t += 1) {
      len += 1;
      changes.push({ chunk: newId(), addr: `p:${len}`, before: null, after: `sha256:${ins[t]}` });
    }
    if (mi < A.length) len += 1;
    i = mi + 1; j = mj + 1;
  }
  return changes;
}
