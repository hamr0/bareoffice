// bareoffice Module 0: docx chunks (paragraphs) with stable IDs, an RFC 6962 Merkle root, and a signed
// hash-chained JSONL ledger, one file per document. Public API: open, read, find, edit, cite, checkCite, verify, history.
import fs from 'node:fs';
import { sha, rootOf, proveChunk, checkProof } from './merkle.js';
import { guardPath, checkActor, isBug } from './guard.js';
import { entryData, replaceEntry } from './zip.js';
import { DOC_XML, loadDocx, paragraphs, soundTags, replaceText, insertAfter, insertBefore, moveParagraph, deleteParagraph, splice, tracksChanges } from './docx.js';
import { newId, diff, applyChanges, replay } from './chunks.js';
import {
  writeAtomic, tempName, publicKey, signingKey, ledgerPath, readLedger, repairTornTail, appendLine, withLock, textMap, findText,
} from './store.js';
import { readDocFile, checkLedger, badShape } from './check.js';

/**
 * @typedef {import('./types.js').Doc} Doc
 * @typedef {import('./types.js').Op} Op
 * @typedef {import('./types.js').Citation} Citation
 * @typedef {import('./types.js').LogLine} LogLine
 */

/** Macro-enabled files (.docm) are readable but never edited (D18): by extension, by content type, by a VBA part. */
function isMacro(/** @type {import('./zip.js').Zip} */ zip, /** @type {string} */ real) {
  if (/\.docm$/i.test(real) || zip.entries.some((e) => e.name === 'word/vbaProject.bin')) return true;
  const ct = zip.entries.find((e) => e.name === '[Content_Types].xml');
  return !!ct && entryData(ct).toString('utf8').includes('macroEnabled');
}

/** The ledger's lines, parsed. A line that is not JSON or not a ledger line is reported by verify; nothing here can go on. @param {string} ledger */
function logLines(ledger) {
  /** @type {LogLine[]} */ let lines;
  try { lines = readLedger(ledger).lines.map((l) => JSON.parse(l)); } catch { throw new Error('ledger has a line that is not valid JSON: run verify'); }
  const bad = lines.findIndex(badShape);
  if (bad >= 0) throw new Error(`ledger line ${bad + 1} is malformed: run verify`);
  return lines;
}

/**
 * Open a docx: assign IDs on first sight, log an `outside` line if the file changed behind our back, then log `open`.
 * The IDs are never cached: they are the ledger replayed (first line's list, then every line's changes).
 * @when Start here: every read, edit and cite goes through the handle this returns. Open again after any outside change or any "file changed since open" error.
 * @fails Throws if the actor is bad, the path is outside what guardPath allows (the store itself, a link into it), the file is too large or not a readable docx, or the ledger does not replay to its last root (run verify). A document.xml with an unclosed `<w:t>` is not a readable docx: it throws 'unclosed <w:t>'. So is one with a character reference beyond Unicode (`&#x110000;` and up): 'bad character reference in word/document.xml'. Throws 'ledger is busy' if another process holds this document's write lock for over 2 seconds (the document and the ledger are read under that lock). A file changed outside bareoffice does not fail: it is logged as an `outside` line.
 * @param {string} file absolute path
 * @param {{actor: string}} opts
 * @returns {Doc}
 * @example
 * const doc = open('/home/me/work/report.docx', { actor: 'agent:a' });
 * doc.ids.length; // the chunks, in order, each { id, h }
 */
export function open(file, { actor } = /** @type {any} */ ({})) {
  checkActor(actor);
  const real = guardPath(file);
  loadDocx(readDocFile(real)); // refuse a bad file before anything is created; read again under the lock
  signingKey(); // after parsing (a bad file creates nothing), before any write (a missing key fails here)
  const ledger = ledgerPath(real);
  // everything that must see the ledger and the document as one pair happens under the lock
  return withLock(ledger, () => {
    fs.rmSync(tempName(real), { force: true }); // what a hard kill in the middle of an atomic write leaves behind
    const buf = readDocFile(real);
    const { zip, paras, hs } = loadDocx(buf);
    const readOnly = isMacro(zip, real);
    let trackChanges = false;
    try { trackChanges = tracksChanges(zip); } catch { /* reading goes on; `edit` asks again and refuses with the reason */ }
    const fileHash = sha(buf);
    repairTornTail(ledger);
    const lines = logLines(ledger);
    /** @type {Doc} */
    const doc = { path: real, ledger, fileHash, ids: [], readOnly, trackChanges };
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
  });
}

/** The file must still be what open() saw. The path is checked again: a link may have been swapped in since. */
function assertFresh(/** @type {Doc} */ doc) {
  const buf = readDocFile(guardPath(doc.path));
  if (sha(buf) !== doc.fileHash) throw new Error('file changed since open: open it again');
  return buf;
}

/**
 * One op worked out on `state`: the next state, what its ledger line says, and the `cuts` of `state.xml` that make it (the
 * target paragraph; for a move, where it was and where it goes). No side effects; throws the refusal.
 * @param {{xml: string, paras: import('./docx.js').Para[], ids: import('./types.js').Chunk[]}} state
 * @param {Op} op
 * @param {{author: string, date: string}} [by] set when Track Changes is on: the edit is written as marks by this author (D44)
 */
function applyOp({ xml, paras, ids }, op, by) {
  let target = ''; // the XML of the paragraph the op points at: nothing outside it is removed
  let from = 0;
  let to = 0;
  const at = (/** @type {unknown} */ cid) => {
    const i = ids.findIndex((x) => x.id === cid);
    if (i < 0) throw new Error(`no such chunk: ${cid}`);
    ({ start: from, end: to } = paras[i]);
    target = xml.slice(from, to);
    // every op finds its target here; editing one copy of a twin would make apps show different words (D30)
    if (paras[i].twin) throw new Error('paragraph is in a text box that Word saved twice: edit refused, change it in Word');
    return i;
  };
  /** @type {string} */ let next;
  /** @type {[number, number, string][]|undefined} */ let cuts;
  /** @type {import('./types.js').Change[]} */ let changes;
  /** @type {string[]} */ let texts;
  /** @type {string|undefined} */ let anchor; // inserts and moves: the chunk the caller pointed at (D29)
  /** @type {{spot: number, start: number}|undefined} */ let moved; // moves only: the new index, and where its XML then starts
  const old = (/** @type {number} */ i) => `sha256:${ids[i].h}`;
  const move = op.op === 'moveAfter' || op.op === 'moveBefore';
  if (move && by) throw new Error('Track Changes is on: move it in Word');
  if (!move && /** @type {any} */ (op).anchor !== undefined) throw new Error(`"anchor" is only for moveAfter and moveBefore, not ${op.op}`);
  if (op.op === 'replace') {
    const i = at(op.chunk);
    next = replaceText(xml, paras[i], op.text, by);
    changes = [{ chunk: op.chunk, addr: `p:${i + 1}`, before: old(i), after: `sha256:${sha(op.text)}` }];
    texts = [paras[i].text, op.text];
  } else if (op.op === 'insertAfter' || op.op === 'insertBefore') {
    const i = at(op.chunk);
    next = (op.op === 'insertAfter' ? insertAfter : insertBefore)(xml, paras[i], op.text, by);
    let spot = i; // where the new paragraph lands: after `i` means after the paragraphs inside it (a text box) too
    if (op.op === 'insertAfter') do spot += 1; while (spot < paras.length && paras[spot].start < paras[i].end);
    changes = [{ chunk: newId(), addr: `p:${spot + 1}`, before: null, after: `sha256:${sha(op.text)}` }];
    texts = [op.text];
    anchor = op.chunk;
  } else if (op.op === 'delete') {
    const i = at(op.chunk);
    next = deleteParagraph(xml, paras[i], by);
    // struck out, the paragraph stays in the file and reads as empty: the same chunk, with no words now
    changes = [{ chunk: op.chunk, addr: `p:${i + 1}`, before: old(i), after: by ? `sha256:${sha('')}` : null }];
    texts = by ? [paras[i].text, ''] : [paras[i].text];
  } else if (op.op === 'moveAfter' || op.op === 'moveBefore') {
    if (/** @type {any} */ (op).text !== undefined) throw new Error(`${op.op} takes no "text": the paragraph moves as it is`);
    if (op.anchor === undefined) throw new Error(`${op.op} needs "anchor", the chunk ID to put the paragraph next to`);
    const r = at(op.anchor);
    const i = at(op.chunk); // last: `target` is the paragraph that moves
    const side = op.op === 'moveAfter' ? 'after' : 'before';
    cuts = moveParagraph(xml, paras[i], paras[r], side);
    const put = side === 'after' ? paras[r].end : paras[r].start;
    const spot = paras.filter((p, k) => k !== i && p.start < put).length;
    if (spot === i) throw new Error('edit changes nothing'); // onto itself, or where it already is
    next = splice(xml, cuts);
    // the same chunk ID, gone from the old place and there at the new one
    changes = [{ chunk: op.chunk, addr: `p:${i + 1}`, before: old(i), after: null }, { chunk: op.chunk, addr: `p:${spot + 1}`, before: null, after: old(i) }];
    texts = [paras[i].text];
    anchor = op.anchor;
    moved = { spot, start: put <= paras[i].start ? put : put - target.length };
  } else throw new Error(`unknown op: ${/** @type {any} */ (op).op}`);
  if (next === xml) throw new Error('edit changes nothing');
  cuts ??= [[from, to, next.slice(from, to + next.length - xml.length)]];
  const nextIds = applyChanges(ids, changes);
  // Text hashes cannot see broken structure, so the tags must be sound (D31). The target is checked as it was too,
  // as a delete can remove a bad tag; the whole old XML only to choose the message.
  if (!soundTags(next) || !soundTags(target)) {
    if (!soundTags(xml)) throw new Error('word/document.xml already has broken tags: edit refused');
    if (!soundTags(next)) throw new Error('edit would break the XML tags of word/document.xml: refused');
  }
  // Safety net: the edited file must parse to exactly the chunk list we are about to log. Hashes cannot tell identical
  // paragraphs apart, so a moved ID must also sit at the very XML that was moved.
  const after = paragraphs(next);
  if (after.length !== nextIds.length || after.some((p, k) => sha(p.text) !== nextIds[k].h) || (moved && after[moved.spot].start !== moved.start)) throw new Error('edit would not apply cleanly: refused');
  return { state: { xml: next, paras: after, ids: nextIds }, cuts, changes, text: textMap(texts), anchor };
}

/**
 * Edit chunks in place: one op, or a list of them applied in order, each seeing the result of the ones before. Every op is
 * checked in memory before anything is written, and before the write lock is taken. Then, under the lock, one op at a time, the write order is intent first: the signed ledger
 * line, then the file (atomic). The line is the intent; if the file never follows, the next open() logs the difference as `outside`.
 * Each op gets its own ledger line. In one list, two `insertAfter` on the same chunk (or two `moveAfter` on the same anchor) land
 * in reverse order, because each goes right after that chunk; and an op cannot point at a paragraph inserted earlier in the same list, as its ID is not known yet.
 * @when You must change the document: replace, insertAfter, insertBefore, delete, moveAfter or moveBefore chunks, found by their IDs. Reorder with a move (`{op: 'moveAfter', chunk, anchor}`): the chunk keeps its ID, history and look. Give a list to make several changes that are all checked before any is written. Only the touched paragraphs' XML changes; a moved one goes over byte for byte. With Track Changes switched on in the document (`doc.trackChanges`), edits are written as Word tracked changes by `<actor> (bareoffice)` and wait until a person accepts or rejects them in Word: a deleted paragraph stays, struck out, and reads as empty.
 * @fails A refusal changes neither the file nor the ledger (nor the handle), for a list too: one bad op refuses them all, and the message names it (`edit 3 of 5: ...`). Refused: an empty list, a bad actor, a macro-enabled file, a log begun by an older bareoffice that read the paragraphs differently (verify reports 'root recomputed from the file differs from last logged root_after', or 'file has N paragraphs, the ledger has M' when the number of paragraphs differs: move the document's log out of the store, keeping it, and open the document again to start a new one), an unknown chunk (also one deleted earlier in the list) or op, an edit that changes nothing, a file changed since open (open it again). Every op, when the document has tracked changes by anyone else, not yet accepted or rejected (settle them in Word; bareoffice's own are the insertions and deletions whose author ends in ' (bareoffice)'), when the chunk is in a text box that Word saved twice, when word/settings.xml cannot be read, or when word/document.xml has, or would get, broken tags (nesting, attributes; this is not XML validation) or holds markup with no end or a raw `<` in an attribute value ('broken markup in word/document.xml'). moveAfter and moveBefore, when "anchor" is missing or "text" is given (and "anchor" on any other op is refused), when the paragraph or the anchor is not directly in the body (table, text box, content control), when the paragraph holds anything but typed text and its look (no section break), tabs, line breaks, non-breaking hyphens, links, and bookmarks that begin and end in it (the message names the element found: move it in Word), when the paragraph is part of a field that spans paragraphs or would land inside one, when it keeps two tables apart or is the last paragraph after a table, and when it is already in that place. replace compares the old and new text word by word and checks each separate change on its own: all are made or none. replace, when a change touches text that is not plain typed text (a field, a form box or other content control that is not a mere wrapper, a symbol or emoji saved twice, ruby, anything unknown; words around it can be changed), when one change would reach across something that is not text (a check box, footnote mark, picture, symbol or equation; comments and bookmarks may be crossed) or add words exactly at one with typed text on both sides (such things are not in the text `find` sees: a non-breaking hyphen is, as "-"), when it would remove a tab, line break or non-breaking hyphen already there (or move one), or when the paragraph holds a text box. replace, insertAfter and insertBefore, when the new text holds a line break (a tab may be written). insertAfter and insertBefore, when the new paragraph would land inside a field that spans paragraphs or inside such a content control. delete, when the paragraph is part of such a field or control, holds a form piece (a content control that is not a mere wrapper, other than a citation, or an old-style form field, in a text box inside it too: remove the paragraph in Word), a section break or a text box, or is the last one a table cell or text box needs. replace, delete and moves of a paragraph that holds a tracked change of bareoffice's own, on its words or its paragraph mark ('the paragraph has an earlier tracked change made by bareoffice': other paragraphs can be edited, and it may still be the anchor of an insert); so a second op on the same paragraph in one list, with Track Changes on. With Track Changes on: moveAfter and moveBefore always ('Track Changes is on: move it in Word'); an insert unless a paragraph follows it in the same body, cell or box, or it goes after the last paragraph of the body; delete unless a paragraph follows in the same body, cell or box, or when the paragraph holds anything but typed text and its look, tabs, line breaks, non-breaking hyphens, links, and bookmarks that begin and end in it (a field, picture, footnote mark, comment, content control and the like: do it in Word); an actor name with a character XML cannot hold. With Track Changes off and changes of bareoffice's still open: an insert or move to a place where rejecting them would join other words to the new paragraph, and delete or move of the last paragraph of a cell, box or body under a struck-out one. The write lock is held only while writing, so a refusal for the content of an edit does not wait for it, and a long list does not keep others out while it is worked out. Also throws 'ledger is busy' (another process held the write lock for over 2 seconds: try again), 'ledger moved on since this document was opened' (open again: another process wrote meanwhile, also while this list was being worked out; nothing was written), and when the file cannot be written after the ledger line (open again; on Windows, where another program that has the file open blocks the save, it is first tried again for up to 1 second in all for a list, counted from the first refused save; a change that program saved meanwhile stops it, but one saved while the file is being checked can be overwritten). If something fails while a list is being written (another program changed the file, a write failed), the ops before it stay written: the message says how many ('2 of 5 edits were written, the rest were not: ...') and the handle matches them.
 * @param {Doc} doc
 * @param {Op|Op[]} ops
 * @param {{actor: string}} opts
 * @returns {void}
 * @example
 * const [hit] = find(doc, 'net 30 days');
 * edit(doc, { op: 'replace', chunk: hit.chunk, text: 'Payment is due within 14 days.' }, { actor: 'agent:a' });
 * edit(doc, [{ op: 'insertAfter', chunk: hit.chunk, text: 'Late payment bears interest.' }, { op: 'delete', chunk: doc.ids[0].id }], { actor: 'agent:a' });
 */
export function edit(doc, ops, { actor } = /** @type {any} */ ({})) {
  checkActor(actor);
  if (doc.readOnly) throw new Error('macro-enabled file: edit refused');
  const many = Array.isArray(ops);
  const list = Array.isArray(ops) ? ops : [ops];
  if (!list.length) throw new Error('no edits: the list is empty');
  signingKey(); // fail before anything is written
  // Worked out before the lock, which is held only to write: a long list takes seconds, and other writers give up after 2.
  // What is read here is checked again under the lock: assertFresh (the file) and appendLine (the ledger) before each line.
  const { zip, xml, paras, hs } = loadDocx(assertFresh(doc));
  // These are the logged bytes, so another reading of them means an older bareoffice wrote the log (PRD known limit 7).
  if (hs.length !== doc.ids.length || doc.ids.some((x, k) => x.h !== hs[k])) {
    throw new Error("this document's log was begun by an older bareoffice that read its paragraphs differently: edit refused, nothing was written. A person can move its log out of the store (keep it: it is the record of the old history) and open the document again, which starts a new log");
  }
  // First every op, in memory. Kept per op: only its own piece of XML.
  let state = { xml, paras, ids: doc.ids };
  const by = tracksChanges(zip) ? { author: actor, date: new Date().toISOString().replace(/\.\d+Z$/, 'Z') } : undefined;
  let root = rootOf(state.ids); // one root per edit: each one's root_after is the next one's root_before
  const plan = list.map((op, n) => {
    let made;
    try { made = applyOp(state, op, by); } catch (e) {
      if (!many || isBug(e)) throw e;
      throw new Error(`edit ${n + 1} of ${list.length}: ${/** @type {Error} */ (e).message}`);
    }
    const { cuts, changes, anchor } = made;
    state = made.state;
    const rootBefore = root;
    root = rootOf(state.ids);
    // copied: a slice of a string keeps the whole string alive
    return { changes, anchor, op: op.op, rootBefore, rootAfter: root, ...structuredClone({ cuts, text: made.text }) };
  });
  // Then write them, one at a time. The lock spans the log lines and the file replaces: never a ledger more than one line ahead of the file.
  withLock(doc.ledger, () => {
    let now = xml;
    const retry = { end: 0, check: () => { assertFresh(doc); } }; // shared by every save of this list
    for (const [written, step] of plan.entries()) {
      try {
        now = splice(now, step.cuts);
        const out = replaceEntry(zip, DOC_XML, Buffer.from(now, 'utf8'));
        const ids = applyChanges(doc.ids, step.changes);
        assertFresh(doc); // right before the line: another program's change made since open stops the edit
        appendLine(doc.ledger, { actor, op: step.op, changes: step.changes, text: step.text, rootBefore: step.rootBefore, rootAfter: step.rootAfter, fileAfter: `sha256:${sha(out)}`, anchor: step.anchor });
        try {
          writeAtomic(doc.path, out, fs.statSync(doc.path).mode & 0o777, retry);
        } catch (e) {
          throw new Error(`edit is logged but the file could not be written (${/** @type {Error} */ (e).message}): open the file again`);
        }
        doc.ids = ids;
        doc.fileHash = sha(out);
      } catch (e) {
        if (!written) throw e;
        throw new Error(`${written} of ${list.length} edits were written, the rest were not: ${/** @type {Error} */ (e).message}`);
      }
    }
  });
}

/**
 * The text of every chunk, from the file as it is now (the same bytes `open` saw). @param {Doc} doc
 */
function chunkTexts(doc) {
  return loadDocx(assertFresh(doc)).paras.map((p) => p.text);
}

/**
 * The chunks and their text, all of them or those from `from` to `to`, counted from 1 like `p:N`, both inclusive. Reads
 * only and is not a ledger line: `open` already logged that the document was read.
 * @when You need the words of the document, or of a stretch of it, not only where some words are (that is `find`).
 * @fails Throws if `from` or `to` is not a whole number of at least 1, if `to` is before `from`, or if the file changed since `open` ("file changed since open"). `to` past the end stops at the end; `from` past the end is an empty array.
 * @param {Doc} doc
 * @param {number} [from] first paragraph; default the first
 * @param {number} [to] last paragraph; default the last
 * @returns {{chunk: string, addr: string, text: string}[]} in document order: chunk ID, position (`p:N`), text
 * @example
 * for (const { addr, text } of read(doc, 1, 20)) console.log(addr, text);
 */
export function read(doc, from = 1, to = undefined) {
  const whole = (/** @type {number} */ n) => Number.isInteger(n) && n >= 1;
  if (!whole(from) || (to !== undefined && (!whole(to) || to < from))) throw new Error('read needs whole numbers of at least 1, with "to" not before "from"');
  return chunkTexts(doc).slice(from - 1, to).map((text, k) => ({ chunk: doc.ids[from - 1 + k].id, addr: `p:${from + k}`, text }));
}

/**
 * Find the chunks whose text contains `text` (exact, case-sensitive). Reads only and is not a ledger line: `open`
 * already logged that the document was read, and `cite` logs what was quoted. Use it to get the chunk ID that `cite` needs.
 * @when You know the words but not the chunk: search first, then cite the quote from the chunk that holds it.
 * @fails Throws if `text` is empty or not a string, or if the file changed since `open` ("file changed since open"). No match is an empty array, not an error.
 * @param {Doc} doc
 * @param {string} text the words to look for
 * @returns {{chunk: string, addr: string, at: number}[]} each hit: chunk ID, its position (`p:N`), and where the first match starts in the chunk (UTF-16 offset)
 * @example
 * const [hit] = find(doc, 'net 30 days');
 * const c = cite(doc, hit.chunk, 'net 30 days', { actor: 'agent:a' });
 */
export function find(doc, text) {
  if (typeof text !== 'string' || text === '') throw new Error('find needs a non-empty string');
  /** @type {{chunk: string, addr: string, at: number}[]} */ const hits = [];
  chunkTexts(doc).forEach((t, i) => {
    const at = t.indexOf(text);
    if (at >= 0) hits.push({ chunk: doc.ids[i].id, addr: `p:${i + 1}`, at });
  });
  return hits;
}

/**
 * Prove that an exact quote sits inside one chunk, and that the chunk sits inside this exact version of the document
 * (Merkle proof to the doc root). Logged as a `cite` line (before == after: nothing changed) whose signed part carries `quote_hash` and whose `text` holds the quote.
 * @when You are about to rely on or hand on a quote from the document: cite it, and give the result to whoever must check it.
 * @fails Throws if the actor is bad, the chunk does not exist, the quote is empty or not a string, the quote is not word for word inside that chunk ("quote is not in that chunk"), the file changed since `open`, or the ledger is busy (another process holds its write lock for over 2 seconds). Nothing is logged when it throws.
 * @param {Doc} doc
 * @param {string} chunkId
 * @param {string} quote the exact words, a substring of the chunk's text
 * @param {{actor: string}} opts
 * @returns {Citation}
 * @example
 * const [hit] = find(doc, 'net 30 days');
 * const c = cite(doc, hit.chunk, 'net 30 days', { actor: 'agent:a' });
 * checkCite(c); // true, offline, with no document
 */
export function cite(doc, chunkId, quote, { actor } = /** @type {any} */ ({})) {
  checkActor(actor);
  return withLock(doc.ledger, () => {
    const texts = chunkTexts(doc);
    const index = doc.ids.findIndex((x) => x.id === chunkId);
    if (index < 0) throw new Error(`no such chunk: ${chunkId}`);
    if (typeof quote !== 'string' || quote === '') throw new Error('quote must be a non-empty string');
    const text = texts[index];
    if (!text.includes(quote)) throw new Error('quote is not in that chunk');
    const proof = proveChunk(doc.ids, index);
    appendLine(doc.ledger, {
      actor, op: 'cite', changes: [{ chunk: chunkId, addr: `p:${index + 1}`, before: proof.chunk_hash, after: proof.chunk_hash }],
      text: textMap([text, quote]), rootBefore: proof.doc_root, rootAfter: proof.doc_root, fileAfter: `sha256:${doc.fileHash}`, quoteHash: `sha256:${sha(quote)}`,
    });
    return { ...proof, text, quote };
  });
}

/**
 * Check a citation on its own, offline, without the document or the ledger: the quote is word for word inside the
 * chunk text, the chunk text hashes to `chunk_hash`, and the proof leads from there to `doc_root`. It proves the quote
 * is in a document whose root is `doc_root`; that this root is the one you trust (the one on a ledger line) is for you to compare.
 * @when You received a citation and must decide whether to trust the quote, without trusting whoever sent it.
 * @fails Never throws. A malformed, altered or incomplete citation returns false.
 * @param {Citation} c the object `cite` returned
 * @returns {boolean}
 * @example
 * if (!checkCite(c)) throw new Error('quote not proven');
 */
export function checkCite(c) {
  try {
    return typeof c.quote === 'string' && c.quote !== '' && typeof c.text === 'string' && c.text.includes(c.quote) && checkProof(c, c.text);
  } catch {
    return false;
  }
}

/**
 * Replay the ledger and check it against the file. Reads only; never throws on a damaged document, it reports.
 * A blanked or removed `text` entry is redaction, not tampering: it is listed in `redacted`, and `ok` stays true.
 * A `text` entry that does not hash to its key is tampering. A `cite` line must carry `quote_hash`, and its text may hold only the chunk and that quote: a swapped quote fails.
 * @when You must know the document and its trail are untouched: before relying on it, after any pause, or when a third party asks. Read only, never changes anything.
 * @fails Does not throw for a damaged document: it returns ok false and names each problem (broken chain, bad signature, a file changed outside bareoffice (the same message appears when a write was interrupted after its ledger line: open the file again: it logs the file as it now stands as an `outside` line by `unknown`, so the interrupted edit does not land), a text entry that was altered). It throws for a path that is refused, and 'ledger is busy' if another process holds the write lock for over 2 seconds (it waits for a write in flight rather than report it as a change; it creates no lock and writes nothing, so it works on a read-only store). With no ledger it returns ok false, 'no log for this file'.
 * @param {string} file absolute path
 * @returns {{ok: boolean, problems: string[], redacted?: {line: number, hash: string}[]}}
 * @example
 * const v = verify('/home/me/work/report.docx');
 * if (!v.ok) console.log(v.problems);
 */
export function verify(file) {
  const real = guardPath(file);
  const ledger = ledgerPath(real);
  if (!fs.existsSync(ledger)) return { ok: false, problems: ['no log for this file'] };
  return checkLedger({ real, ledger, pub: publicKey(), samePath: true }).result;
}

/**
 * The ledger read back, with before/after texts from its text maps (null when redacted). A `cite` event also carries `quote`: the quoted words, or null when redacted or not matching its signed `quote_hash`. An `insertAfter`, `insertBefore`, `moveAfter` or `moveBefore` event carries `anchor`: the chunk ID the caller pointed at; a move's two changes are the same chunk, at its old address and at its new one. An `open` event carries `version`, the bareoffice that wrote it (absent on older lines). One chunk, or the whole document.
 * @when You need to know who changed what and when: the whole timeline of the document, or of one chunk by its ID (the ID survives inserts and deletes).
 * @fails Throws if the path is refused, there is no ledger for the file ('no log for this file'), or a ledger line is not valid JSON or is malformed (the message says which, run verify). A redacted text comes back as null, not an error.
 * @param {string} file absolute path
 * @param {string} [chunkId]
 * @returns {{seq: number, ts: string, actor: string, op: string, version?: string, quote?: string|null, anchor?: string, changes: {chunk: string, addr: string, before: string|null, after: string|null, before_text: string|null, after_text: string|null}[]}[]}
 * @example
 * for (const e of history('/home/me/work/report.docx', chunkId)) console.log(e.seq, e.actor, e.op, e.changes[0].after_text);
 */
export function history(file, chunkId) {
  const real = guardPath(file);
  const ledger = ledgerPath(real);
  if (!fs.existsSync(ledger)) throw new Error('no log for this file');
  const lines = logLines(ledger);
  return lines.map((l, k) => ({ o: l.signed, k })).map(({ o, k }) => ({
    seq: o.seq, ts: o.ts, actor: o.actor, op: o.op,
    ...(o.version ? { version: o.version } : {}),
    ...(o.quote_hash ? { quote: findText([lines[k]], o.quote_hash) } : {}),
    ...(o.anchor ? { anchor: o.anchor } : {}),
    changes: o.changes.filter((c) => !chunkId || c.chunk === chunkId).map((c) => ({
      ...c, before_text: findText([lines[k]], c.before), after_text: findText([lines[k]], c.after),
    })),
  })).filter((e) => !chunkId || e.changes.length);
}
