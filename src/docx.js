// borrowed-from: fwdloop src/docx.js@1ef038e1 (paragraph + <w:t> text scan, entity decoding).
// Adapted: paragraphs are found with a depth scan (a text box can nest a paragraph inside a paragraph),
// <w:pPr> is masked out (its <w:tab> entries are tab STOPS, not tab characters), and paragraphs are
// edited IN PLACE: only the characters that change are rewritten, and the raw XML around them
// (numeric entities such as &#8212; included) is kept byte for byte.
import { readZip, entryData } from './zip.js';
import { sha } from './merkle.js';

export const DOC_XML = 'word/document.xml';

const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const ENTITY = /&(amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);/g;
/** @param {string} s */
const decode = (s) => s.replace(ENTITY, (_, e) => (
  e[0] === '#' ? String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)) : ENT[e]));
/** @param {string} s */
const encode = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

// Paragraphs, table cells and nested tables, in one pass. `<w:tc(?=[\s>/])` does not match <w:tcPr>, nor <w:tbl...> <w:tblPr>.
const TAG = /<w:p(?=[\s>/])[^>]*?(\/?)>|<\/w:p>|<w:tc(?=[\s>/])[^>]*>|<\/w:tc>|<w:tbl(?=[\s>/])[^>]*>/g;
// `<w:t(?:\s[^>]*[^>/])?>` does not match a self-closed `<w:t />` (it would swallow text up to the next </w:t>).
const SEG = /<w:t(?:\s[^>]*[^>/])?>([\s\S]*?)<\/w:t>|<w:tab(?=[\s/])[^>]*\/>|<w:(?:br|cr)(?=[\s/])[^>]*\/>/g;

/**
 * @typedef {object} Seg
 * @property {'t'|'fixed'} kind a <w:t> run text, or one tab / line break
 * @property {number} a start offset in the paragraph text
 * @property {number} b end offset in the paragraph text
 * @property {string} text
 * @property {number} [tagStart] xml offset of <w:t
 * @property {number} [innerStart] xml offset of the text inside <w:t>
 * @property {number} [innerEnd]
 */
/**
 * @typedef {object} Para
 * @property {number} start xml offset of <w:p
 * @property {number} end xml offset after </w:p>
 * @property {number} openEnd xml offset after the opening tag
 * @property {boolean} leaf holds no nested paragraph (no text box)
 * @property {Seg[]} segs
 * @property {string} text
 * @property {boolean} mustStay deleting it would leave a table cell without a closing paragraph
 */

/**
 * Every paragraph in document.xml, in order.
 * @param {string} xml
 * @returns {Para[]}
 */
export function paragraphs(xml) {
  /** @type {any[]} */ const spans = [];
  /** @type {any[]} */ const stack = []; // open paragraphs and cells
  TAG.lastIndex = 0;
  for (let m = TAG.exec(xml); m; m = TAG.exec(xml)) {
    const t = m[0];
    const top = stack[stack.length - 1];
    if (t === '</w:p>') {
      const s = stack.pop();
      if (!s || s.kind !== 'p') throw new Error('unbalanced </w:p>');
      s.end = m.index + t.length;
      if (stack.length && stack[stack.length - 1].kind === 'p') stack[stack.length - 1].children.push(s);
    } else if (t === '</w:tc>') {
      if (!top || top.kind !== 'tc') throw new Error('unbalanced </w:tc>');
      stack.pop();
    } else if (t.startsWith('<w:tc')) {
      stack.push({ kind: 'tc', kids: [] });
    } else if (t.startsWith('<w:tbl')) {
      if (top && top.kind === 'tc') top.kids.push('tbl');
    } else {
      const s = { kind: 'p', start: m.index, openEnd: m.index + t.length, end: -1, children: [], cell: top && top.kind === 'tc' ? top : null };
      spans.push(s);
      if (s.cell) s.cell.kids.push(s);
      if (m[1] === '/') { s.end = s.openEnd; if (top && top.kind === 'p') top.children.push(s); } else stack.push(s);
    }
  }
  if (stack.length) throw new Error('unclosed <w:p> or <w:tc>');
  for (const p of spans) {
    const masked = p.children.map((/** @type {any} */ c) => [c.start, c.end]);
    const pPr = /^\s*<w:pPr>[\s\S]*?<\/w:pPr>/.exec(xml.slice(p.openEnd, p.end));
    if (pPr) masked.push([p.openEnd, p.openEnd + pPr[0].length]);
    p.leaf = p.children.length === 0;
    p.segs = [];
    let pos = 0;
    SEG.lastIndex = p.openEnd;
    for (let m = SEG.exec(xml); m && m.index < p.end; m = SEG.exec(xml)) {
      if (masked.some(([a, b]) => m.index >= a && m.index < b)) continue;
      if (m[1] !== undefined) {
        const innerStart = m.index + m[0].indexOf('>') + 1;
        const text = decode(m[1]);
        p.segs.push({ kind: 't', tagStart: m.index, innerStart, innerEnd: innerStart + m[1].length, a: pos, b: pos + text.length, text });
        pos += text.length;
      } else {
        p.segs.push({ kind: 'fixed', a: pos, b: pos + 1, text: m[0].startsWith('<w:tab') ? '\t' : '\n' });
        pos += 1;
      }
    }
    p.text = p.segs.map((/** @type {Seg} */ s) => s.text).join('');
    // A cell must end with a paragraph: the last paragraph of a cell may go only if a paragraph sits right before it.
    const kids = p.cell ? p.cell.kids : [];
    p.mustStay = !!p.cell && kids[kids.length - 1] === p && (kids.length < 2 || kids[kids.length - 2] === 'tbl');
    delete p.children; delete p.cell;
  }
  return spans;
}

/**
 * Raw offset inside an XML text for decoded offset `k` (a numeric entity counts as its decoded characters).
 * Offsets always sit on a character boundary because the caller never splits a surrogate pair.
 * @param {string} raw
 * @param {number} k
 */
function rawIndex(raw, k) {
  let decoded = 0;
  let rawPos = 0;
  for (const m of raw.matchAll(ENTITY)) { // matchAll clones the regex: decode() shares ENTITY and would reset its lastIndex
    if (decoded >= k) break;
    const plain = m.index - rawPos;
    if (decoded + plain >= k) break;
    decoded += plain + decode(m[0]).length;
    rawPos = m.index + m[0].length;
  }
  return rawPos + (k - decoded);
}

/**
 * Text an agent may write: no tab or line break (v1), nothing XML cannot hold, no lone surrogate.
 * @param {unknown} text
 * @returns {asserts text is string}
 */
export function checkText(text) {
  if (typeof text !== 'string') throw new Error('new text must be a string');
  if (/[\t\n\r]/.test(text)) throw new Error('new text has a tab or line break: not in v1');
  if (/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/.test(text)) {
    throw new Error('new text has a character XML cannot hold');
  }
}

/**
 * Replace a paragraph's text in place. Only the changed middle (old text minus the common prefix and suffix)
 * moves: it lands in the run where the change starts, so unchanged characters keep their run, their formatting
 * and their original XML spelling.
 * @param {string} xml
 * @param {Para} p
 * @param {string} next
 * @returns {string} the new document.xml
 */
export function replaceText(xml, p, next) {
  if (!p.leaf) throw new Error('paragraph holds a text box: edit refused');
  if (typeof next !== 'string') throw new Error('new text must be a string');
  const old = p.text;
  if (old === next) return xml;
  let pre = 0;
  while (pre < old.length && pre < next.length && old[pre] === next[pre]) pre += 1;
  if (pre > 0 && /[\uD800-\uDBFF]/.test(old[pre - 1]) && pre < old.length) pre -= 1; // never split a surrogate pair
  let suf = 0;
  while (suf < old.length - pre && suf < next.length - pre && old[old.length - 1 - suf] === next[next.length - 1 - suf]) suf += 1;
  if (suf > 0 && /[\uDC00-\uDFFF]/.test(old[old.length - suf])) suf -= 1;
  const lo = pre; const hi = old.length - suf;
  const repl = next.slice(pre, next.length - suf);
  checkText(repl); // tabs and line breaks may stay where they are, but cannot be written
  if (p.segs.some((s) => s.kind === 'fixed' && s.a >= lo && s.b <= hi)) throw new Error('edit removes a tab or line break: not in v1');
  const ts = p.segs.filter((s) => s.kind === 't');
  if (ts.length === 0) {
    if (old !== '') throw new Error('paragraph holds only tabs or line breaks: edit refused');
    const run = `<w:r><w:t xml:space="preserve">${encode(next)}</w:t></w:r>`;
    return p.end === p.openEnd
      ? `${xml.slice(0, p.start)}${xml.slice(p.start, p.openEnd - 2)}>${run}</w:p>${xml.slice(p.end)}`
      : `${xml.slice(0, p.end - 6)}${run}${xml.slice(p.end - 6)}`;
  }
  // The anchor run takes the new characters: the run holding position lo, else (pure insert at a run's end) the run ending at lo.
  const anchor = ts.find((s) => s.a <= lo && lo < s.b) ?? ts.find((s) => s.b === lo) ?? ts[ts.length - 1];
  let out = xml;
  for (const s of [...ts].reverse()) { // right to left, so earlier offsets stay valid
    const touched = s === anchor || (s.a < hi && s.b > lo);
    if (!touched) continue;
    const keepL = Math.max(s.a, Math.min(s.b, lo)) - s.a; // decoded characters kept on the left
    const keepR = s.b - Math.min(s.b, Math.max(s.a, hi)); // ... and on the right
    const raw = xml.slice(s.innerStart, s.innerEnd);
    const inner = raw.slice(0, rawIndex(raw, keepL)) + (s === anchor ? encode(repl) : '') + raw.slice(rawIndex(raw, s.text.length - keepR));
    out = out.slice(0, s.innerStart) + inner + out.slice(s.innerEnd);
    const text = decode(inner);
    const tag = out.slice(s.tagStart, s.innerStart);
    if (/^\s|\s$/.test(text) && !/xml:space="preserve"/.test(tag)) {
      out = `${out.slice(0, s.tagStart)}${tag.replace(/^<w:t/, '<w:t xml:space="preserve"')}${out.slice(s.innerStart)}`;
    }
  }
  return out;
}

/** A new paragraph that copies `ref`'s paragraph properties (minus any section break), holding `text`. */
function newParagraph(xml, ref, text) {
  checkText(text);
  const pPr = /^\s*(<w:pPr>[\s\S]*?<\/w:pPr>)/.exec(xml.slice(ref.openEnd, ref.end));
  const props = pPr ? pPr[1].replace(/<w:sectPr[\s\S]*?<\/w:sectPr>/, '') : '';
  return `<w:p>${props}<w:r><w:t xml:space="preserve">${encode(text)}</w:t></w:r></w:p>`;
}

/** @param {string} xml @param {Para} p @param {string} text */
export const insertAfter = (xml, p, text) => xml.slice(0, p.end) + newParagraph(xml, p, text) + xml.slice(p.end);
/** @param {string} xml @param {Para} p @param {string} text */
export const insertBefore = (xml, p, text) => xml.slice(0, p.start) + newParagraph(xml, p, text) + xml.slice(p.start);

/** @param {string} xml @param {Para} p */
export function deleteParagraph(xml, p) {
  if (/<w:sectPr/.test(xml.slice(p.start, p.end))) throw new Error('paragraph holds a section break: delete refused');
  if (p.mustStay) throw new Error('last paragraph in a table cell: delete refused');
  return xml.slice(0, p.start) + xml.slice(p.end);
}

/**
 * Read a docx: the zip, word/document.xml, its paragraphs, and the text hash of each.
 * @param {Buffer} buf
 */
export function loadDocx(buf) {
  const zip = readZip(buf);
  const entry = zip.entries.find((e) => e.name === DOC_XML);
  if (!entry) throw new Error(`not a docx: no ${DOC_XML}`);
  const xml = entryData(entry).toString('utf8');
  const paras = paragraphs(xml);
  return { zip, xml, paras, hs: paras.map((p) => sha(p.text)) };
}
