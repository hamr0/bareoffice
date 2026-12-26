// borrowed-from: fwdloop src/docx.js@1ef038e1 (central-directory walk, bounded inflate, size + crc checks).
// Adapted: reads EVERY entry instead of one, keeps each entry's raw local record bytes, and adds
// replaceEntry(), which rewrites one entry and copies every other entry's bytes unchanged.
// Refused: zip64 and encrypted entries. Entry names are only compared, never used as paths (no zip-slip).
import { inflateRawSync, deflateRawSync, crc32 } from 'node:zlib';

const EOCD_SIG = 0x06054b50;
const CDIR_SIG = 0x02014b50;
const LOCAL_SIG = 0x04034b50;
/** Inflate cap per entry: a small zip can never expand past this. */
export const MAX_UNCOMPRESSED_BYTES = 64 * 1024 * 1024;

/** @type {(unzip: () => Buffer) => Buffer} */ let gate = (unzip) => unzip();
/**
 * Not public API. `fn` runs every unzip of this thread: it must call `unzip` and give back what it returns, or throw to
 * stop it. How the MCP worker keeps from being ended in the middle of one, which aborts Node (D40).
 * @param {typeof gate} fn
 */
export function setUnzipGate(fn) { gate = fn; }

/**
 * @typedef {object} ZipEntry
 * @property {string} name
 * @property {number} flags
 * @property {number} method
 * @property {number} crc
 * @property {number} compSize
 * @property {number} uncompSize
 * @property {number} localOffset
 * @property {Buffer} central raw central-directory record
 * @property {Buffer} local raw local record: header + data + any descriptor
 */
/** @typedef {{entries: ZipEntry[], comment: Buffer}} Zip */

/** @param {Buffer} buf */
function findEocd(buf) {
  const start = Math.max(0, buf.length - 22 - 65535);
  for (let i = buf.length - 22; i >= start; i -= 1) if (buf.readUInt32LE(i) === EOCD_SIG) return i;
  return -1;
}

/**
 * Parse the central directory. Each entry keeps the raw bytes of its local record.
 * @param {Buffer} buf
 * @returns {Zip}
 */
export function readZip(buf) {
  const eocd = findEocd(buf);
  if (eocd === -1) throw new Error('not a zip: no end-of-central-directory');
  const total = buf.readUInt16LE(eocd + 10);
  const cdirOffset = buf.readUInt32LE(eocd + 16);
  if (total === 0xffff || cdirOffset === 0xffffffff) throw new Error('zip64 not supported');
  /** @type {ZipEntry[]} */
  const entries = [];
  let off = cdirOffset;
  for (let i = 0; i < total; i += 1) {
    if (off + 46 > buf.length || buf.readUInt32LE(off) !== CDIR_SIG) throw new Error(`not a zip: bad central entry ${i}`);
    const nameLen = buf.readUInt16LE(off + 28);
    const extraLen = buf.readUInt16LE(off + 30);
    const commentLen = buf.readUInt16LE(off + 32);
    const end = off + 46 + nameLen + extraLen + commentLen;
    if (end > buf.length) throw new Error(`not a zip: bad central entry ${i}`);
    if (buf.readUInt32LE(off + 20) === 0xffffffff || buf.readUInt32LE(off + 24) === 0xffffffff || buf.readUInt32LE(off + 42) === 0xffffffff) throw new Error('zip64 not supported');
    entries.push({
      name: buf.toString('utf8', off + 46, off + 46 + nameLen),
      flags: buf.readUInt16LE(off + 8),
      method: buf.readUInt16LE(off + 10),
      crc: buf.readUInt32LE(off + 16),
      compSize: buf.readUInt32LE(off + 20),
      uncompSize: buf.readUInt32LE(off + 24),
      localOffset: buf.readUInt32LE(off + 42),
      central: Buffer.from(buf.subarray(off, end)),
      local: Buffer.alloc(0),
    });
    off = end;
  }
  // A local record runs from its offset to the next record (or the central directory): this keeps descriptors and padding.
  const sorted = [...entries].sort((a, b) => a.localOffset - b.localOffset);
  sorted.forEach((e, i) => {
    const next = i + 1 < sorted.length ? sorted[i + 1].localOffset : cdirOffset;
    if (e.localOffset + 30 > buf.length || buf.readUInt32LE(e.localOffset) !== LOCAL_SIG) throw new Error(`not a zip: bad local header: ${e.name}`);
    if (e.flags & 1) throw new Error(`encrypted entry: ${e.name}`);
    e.local = Buffer.from(buf.subarray(e.localOffset, next));
  });
  return { entries, comment: Buffer.from(buf.subarray(eocd + 22)) };
}

/**
 * Inflate one entry, bounded: declared size first, real size via maxOutputLength, then size and crc.
 * @param {ZipEntry} entry
 * @returns {Buffer}
 */
export function entryData(entry) {
  if (entry.uncompSize > MAX_UNCOMPRESSED_BYTES) throw new Error(`${entry.name} too large`);
  const nameLen = entry.local.readUInt16LE(26);
  const extraLen = entry.local.readUInt16LE(28);
  const raw = entry.local.subarray(30 + nameLen + extraLen, 30 + nameLen + extraLen + entry.compSize);
  let data;
  if (entry.method === 0) data = Buffer.from(raw);
  else if (entry.method === 8) data = gate(() => inflateRawSync(raw, { maxOutputLength: MAX_UNCOMPRESSED_BYTES }));
  else throw new Error(`unsupported method ${entry.method}`);
  if (data.length !== entry.uncompSize) throw new Error(`${entry.name}: size mismatch`);
  if (crc32(data) !== entry.crc) throw new Error(`${entry.name}: crc mismatch`);
  return data;
}

/**
 * A new zip where `name` holds `data`; every other entry's local and central record is copied byte for byte.
 * @param {Zip} zip
 * @param {string} name
 * @param {Buffer} data
 * @returns {Buffer}
 */
export function replaceEntry(zip, name, data) {
  const parts = [];
  const centrals = [];
  let offset = 0;
  const order = [...zip.entries].sort((a, b) => a.localOffset - b.localOffset);
  for (const e of order) {
    let local = e.local;
    const central = Buffer.from(e.central);
    if (e.name === name) {
      const comp = deflateRawSync(data);
      const crc = crc32(data);
      const nameBuf = Buffer.from(e.name, 'utf8');
      const head = Buffer.alloc(30);
      e.local.copy(head, 0, 0, 30); // keep version, time, date
      head.writeUInt16LE(e.flags & ~0x0008, 6); // no data descriptor: sizes are in the header
      head.writeUInt16LE(8, 8);
      head.writeUInt32LE(crc, 14);
      head.writeUInt32LE(comp.length, 18);
      head.writeUInt32LE(data.length, 22);
      head.writeUInt16LE(nameBuf.length, 26);
      head.writeUInt16LE(0, 28);
      local = Buffer.concat([head, nameBuf, comp]);
      central.writeUInt16LE(e.flags & ~0x0008, 8);
      central.writeUInt16LE(8, 10);
      central.writeUInt32LE(crc, 16);
      central.writeUInt32LE(comp.length, 20);
      central.writeUInt32LE(data.length, 24);
    }
    central.writeUInt32LE(offset, 42);
    parts.push(local);
    centrals.push(central);
    offset += local.length;
  }
  const cdir = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(EOCD_SIG, 0);
  eocd.writeUInt16LE(order.length, 8);
  eocd.writeUInt16LE(order.length, 10);
  eocd.writeUInt32LE(cdir.length, 12);
  eocd.writeUInt32LE(offset, 16);
  eocd.writeUInt16LE(zip.comment.length, 20);
  return Buffer.concat([...parts, cdir, eocd, zip.comment]);
}
