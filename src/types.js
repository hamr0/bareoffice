// Shared shapes. JSDoc only: tsc turns these into types/types.d.ts.

/** @typedef {{id: string, h: string}} Chunk A chunk's stable ID and the sha256 hex of its text. */

/**
 * One changed chunk. before/after are `sha256:<hex>`, null when the chunk is created / removed.
 * `addr` is human-readable: the position after the change (created, replaced) or before it (removed).
 * @typedef {{chunk: string, addr: string, before: string|null, after: string|null}} Change
 */

/**
 * @typedef {object} LogLine
 * @property {number} seq
 * @property {string|null} prev sha256 of the previous raw line
 * @property {string} ts
 * @property {string} actor
 * @property {string} op open | cite | replace | insertAfter | insertBefore | delete | outside
 * @property {Change[]} changes
 * @property {string} root_before
 * @property {string} root_after
 * @property {string} file_after
 * @property {string} [sig]
 */

/**
 * An open document handle. Do not edit its fields; pass it back to edit() and cite().
 * @typedef {object} Doc
 * @property {string} path the resolved real path of the file
 * @property {string} dir this document's folder in the store
 * @property {string} fileHash sha256 hex of the file as last seen
 * @property {Chunk[]} ids the chunks, in document order
 * @property {boolean} readOnly macro-enabled file: readable, edits refused
 */

/**
 * @typedef {{op: 'replace', chunk: string, text: string}
 *   | {op: 'insertAfter', chunk: string, text: string}
 *   | {op: 'insertBefore', chunk: string, text: string}
 *   | {op: 'delete', chunk: string}} Op
 */

/** @typedef {{doc_root: string, chunk: string, chunk_hash: string, index: number, size: number, proof: string[]}} Citation */
export {};
