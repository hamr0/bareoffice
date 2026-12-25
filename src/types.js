// Shared shapes. JSDoc only: tsc turns these into types/types.d.ts.

/** @typedef {{id: string, h: string}} Chunk A chunk's stable ID and the sha256 hex of its text. */

/**
 * One changed chunk. before/after are `sha256:<hex>`, null when the chunk is created / removed.
 * `addr` is human-readable: the position after the change (created, replaced) or before it (removed). A move line holds two changes of one chunk: removed, then created.
 * @typedef {{chunk: string, addr: string, before: string|null, after: string|null}} Change
 */

/**
 * The part of a ledger line that is chained and signed. The first line (seq 0, op `open`) also carries the
 * document's real path and the full initial chunk list.
 * @typedef {object} Signed
 * @property {number} seq
 * @property {string|null} prev sha256 of the previous line's signed part + sig
 * @property {string} ts
 * @property {string} actor
 * @property {string} op open | cite | replace | insertAfter | insertBefore | delete | moveAfter | moveBefore | outside
 * @property {Change[]} changes
 * @property {string} root_before
 * @property {string} root_after
 * @property {string} file_after
 * @property {string} [quote_hash] cite lines only: sha256 of the quoted words (D27), so the ledger proves which words were quoted
 * @property {string} [anchor] insert and move lines only: the chunk ID the caller pointed at (D29)
 * @property {string} [version] open lines only: the bareoffice that wrote it (D43); older ledgers have none
 * @property {string} [path]
 * @property {Chunk[]} [ids]
 */

/**
 * One ledger line. `text` is not signed or chained: it maps each before/after hash to its paragraph text, and
 * can be blanked or removed (redaction) without breaking the chain.
 * @typedef {{signed: Signed, sig: string, text: Record<string, string>}} LogLine
 */

/**
 * An open document handle. Do not edit its fields; pass it back to edit() and cite().
 * @typedef {object} Doc
 * @property {string} path the resolved real path of the file
 * @property {string} ledger this document's ledger file in the store
 * @property {string} fileHash sha256 hex of the file as last seen
 * @property {Chunk[]} ids the chunks, in document order
 * @property {boolean} readOnly macro-enabled file: readable, edits refused
 * @property {boolean} trackChanges Track Changes is switched on in the document: edits are written as tracked changes, which wait for a person in Word
 */

/**
 * @typedef {{op: 'replace', chunk: string, text: string}
 *   | {op: 'insertAfter', chunk: string, text: string}
 *   | {op: 'insertBefore', chunk: string, text: string}
 *   | {op: 'delete', chunk: string}
 *   | {op: 'moveAfter', chunk: string, anchor: string}
 *   | {op: 'moveBefore', chunk: string, anchor: string}} Op
 */

/**
 * What `cite` returns and `checkCite` needs, nothing else: the Merkle proof (doc_root, chunk, chunk_hash, index, size,
 * proof), the chunk's full `text` (it must hash to chunk_hash), and the `quote` (a substring of that text).
 * @typedef {{doc_root: string, chunk: string, chunk_hash: string, index: number, size: number, proof: string[], text: string, quote: string}} Citation
 */
export {};
