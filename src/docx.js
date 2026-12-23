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

// Paragraphs, table cells, text box contents and nested tables, in one pass. `<w:tc(?=[\s>/])` does not match <w:tcPr>, nor <w:tbl...> <w:tblPr>.
// Also <mc:AlternateContent> and its branches. Their `[^<>]*` never swallows a tag after them.
const TAG = /<w:p(?=[\s>/])[^>]*?(\/?)>|<\/w:p>|<w:tc(?=[\s>/])[^>]*>|<\/w:tc>|<w:tbl(?=[\s>/])[^>]*>|<w:txbxContent(?=[\s>/])[^>]*>|<\/w:txbxContent>|<mc:AlternateContent(?=[\s>/])[^<>]*>|<\/mc:AlternateContent>|<mc:(?:Choice|Fallback)(?=[\s>/])/g;
// What one paragraph holds, searched in its own gaps only: a <w:t> opening tag (group 1), a tab, a line break.
// A self-closed `<w:t />` matches here too and is skipped after the match: a regex that refused it would rescan it from every `<w:t `.
const OWN = /(<w:t(?:\s[^>]*)?>)|<w:tab(?=[\s/])[^>]*\/>|<w:(?:br|cr)(?=[\s/])[^>]*\/>/g;
const PPR = /\s*<w:pPr>/y;
// One element tag: the name, then anything up to the `>`; a `>` inside a quoted value does not end it.
// The lookahead keeps the name from being split, so a tag with no end fails in linear time.
const ELEMENT = /<(\/?)([^\s<>\/!?"'=]+)(?=[\s\/>])[^<>"']*(?:(?:"[^"]*"|'[^']*')[^<>"']*)*>/y;
// One attribute, name="value". Sticky, one after the other: what a quoted value holds is never read as an attribute.
const ATTR = /\s+([^\s<>\/"'=]+)\s*=\s*(?:"[^"]*"|'[^']*')/y;
const TAG_END = /\s*\/?>/y;
// A doctype: quoted strings and an [internal subset], which has quoted strings, comments and instructions of its own. Each part has one way to match.
const DOCTYPE = /<!DOCTYPE[^[>"']*(?:(?:"[^"]*"|'[^']*'|\[[^\]"'<]*(?:(?:"[^"]*"|'[^']*'|<!--[^-]*(?:-(?!->)[^-]*)*-->|<\?[^?]*(?:\?(?!>)[^?]*)*\?>|<(?!!--|\?))[^\]"'<]*)*\])[^[>"']*)*>/y;
// What an inserted paragraph must not copy from its neighbour: a section break, and tracked-change records.
const UNCOPIED = new Set(['w:sectPr', 'w:pPrChange', 'w:rPrChange', 'w:ins', 'w:del', 'w:moveFrom', 'w:moveTo', 'w:numberingChange']);

/**
 * Every element tag of `xml` from offset `from` on. Comments, CDATA, processing instructions and a doctype are skipped.
 * Throws on markup that has no end.
 * @param {string} xml
 * @param {number} [from]
 */
function* tags(xml, from = 0) {
  const broken = () => new Error('broken markup in word/document.xml');
  let i = xml.indexOf('<', from);
  while (i >= 0) {
    if (xml.startsWith('<!DOCTYPE', i)) {
      DOCTYPE.lastIndex = i;
      if (!DOCTYPE.test(xml)) throw broken();
      i = DOCTYPE.lastIndex;
    } else if (xml[i + 1] === '!' || xml[i + 1] === '?') {
      const [open, close] = xml[i + 1] === '?' ? ['<?', '?>'] : xml[i + 2] === '-' ? ['<!--', '-->'] : ['<![CDATA[', ']]>'];
      const at = xml.startsWith(open, i) ? xml.indexOf(close, i + open.length) : -1;
      if (at < 0) throw broken();
      i = at + close.length;
    } else {
      ELEMENT.lastIndex = i;
      const m = ELEMENT.exec(xml);
      if (!m) throw broken();
      const start = i;
      i = ELEMENT.lastIndex;
      yield { name: m[2], close: m[1] === '/', empty: m[0].endsWith('/>'), start, end: i };
    }
    i = xml.indexOf('<', i);
  }
}

/**
 * Do the tags of `xml` pair up and nest, with every attribute written name="value" and none twice on one tag?
 * Names are compared as written (no namespaces). Tags and attributes only: this is not an XML validator.
 * @param {string} xml
 */
export function soundTags(xml) {
  /** @type {string[]} */ const open = [];
  try {
    for (const t of tags(xml)) {
      if (t.close) { if (t.empty || open.pop() !== t.name) return false; } else if (!t.empty) open.push(t.name);
      let at = t.start + (t.close ? 2 : 1) + t.name.length;
      if (xml[at] === '>') continue; // most tags: no attributes
      let first = '';
      /** @type {Set<string>|null} */ let seen = null; // made for a second attribute only
      ATTR.lastIndex = at;
      for (let m = ATTR.exec(xml); m; m = ATTR.exec(xml)) {
        if (t.close) return false;
        if (!first) first = m[1];
        else {
          seen ??= new Set([first]);
          if (seen.has(m[1])) return false;
          seen.add(m[1]);
        }
        at = ATTR.lastIndex;
      }
      TAG_END.lastIndex = at;
      if (!TAG_END.test(xml) || TAG_END.lastIndex !== t.end) return false; // something that is not an attribute
    }
  } catch {
    return false;
  }
  return open.length === 0;
}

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
 * @property {boolean} leaf holds no nested paragraph (no text box); a paragraph inside a table cell inside it counts as nested
 * @property {Seg[]} segs
 * @property {string} text
 * @property {'table cell'|'text box'|null} mustStay deleting it would leave this container without a closing paragraph
 * @property {boolean} twin inside an AlternateContent with paragraphs in more than one branch: the same words saved twice
 * @property {boolean} twinText some of its own text sits inside an AlternateContent within it: those words may be saved twice too
 */

/**
 * Every paragraph in document.xml, in order.
 * @param {string} xml
 * @returns {Para[]}
 */
export function paragraphs(xml) {
  /** @type {any[]} */ const spans = [];
  /** @type {any[]} */ const stack = []; // open paragraphs, cells and text boxes; `up` is the nearest paragraph around an entry, cells and boxes skipped
  // Open AlternateContents, apart from `stack`: a stray or unclosed mc tag is ignored, never a refusal to read.
  /** @type {{first: number, branches: number, seen: boolean, at: number, para: any}[]} */ const alts = [];
  /** @type {number[]} */ const twins = []; // +1 where a twin's paragraphs start, -1 after they end
  const holdsParagraph = () => {
    const alt = alts[alts.length - 1];
    if (alt && !alt.seen) { alt.seen = true; alt.branches += 1; }
  };
  const tags = xml.slice(0, xml.lastIndexOf('>') + 1); // a `<w:p ` with no `>` after it would otherwise scan to the end each time
  TAG.lastIndex = 0;
  for (let m = TAG.exec(tags); m; m = TAG.exec(tags)) {
    const t = m[0];
    const top = stack[stack.length - 1];
    const up = !top ? null : top.kind === 'p' ? top : top.up;
    if (t === '</mc:AlternateContent>') {
      const alt = alts.pop();
      if (!alt) continue;
      if (alt.para && alt.para === up) { // opened and closed inside one paragraph: keep the outermost ranges only, in order
        while (up.ranges.length && up.ranges[up.ranges.length - 1][0] > alt.at) up.ranges.pop();
        up.ranges.push([alt.at, m.index]);
      }
      if (!alt.branches) continue;
      holdsParagraph(); // the branch around it holds these paragraphs too
      if (alt.branches > 1) {
        twins[alt.first] = (twins[alt.first] ?? 0) + 1;
        twins[spans.length] = (twins[spans.length] ?? 0) - 1;
      }
    } else if (t.startsWith('<mc:AlternateContent')) {
      if (!t.endsWith('/>')) alts.push({ first: spans.length, branches: 0, seen: false, at: m.index, para: up });
    } else if (t.startsWith('<mc:')) { // Choice or Fallback: a new branch starts
      const alt = alts[alts.length - 1];
      if (alt) alt.seen = false;
    } else if (t === '</w:p>') {
      const s = stack.pop();
      if (!s || s.kind !== 'p') throw new Error('unbalanced </w:p>');
      s.end = m.index + t.length;
      if (s.up) s.up.children.push(s);
    } else if (t === '</w:tc>') {
      if (!top || top.kind !== 'tc') throw new Error('unbalanced </w:tc>');
      stack.pop();
    } else if (t === '</w:txbxContent>') {
      if (!top || top.kind !== 'box') throw new Error('unbalanced </w:txbxContent>');
      stack.pop();
    } else if (t.startsWith('<w:tc')) {
      stack.push({ kind: 'tc', kids: [], up });
    } else if (t.startsWith('<w:txbxContent')) {
      if (!t.endsWith('/>')) stack.push({ kind: 'box', kids: [], up });
    } else if (t.startsWith('<w:tbl')) {
      if (top && top.kind !== 'p') top.kids.push('tbl');
    } else {
      const s = { kind: 'p', start: m.index, openEnd: m.index + t.length, end: -1, children: [], ranges: [], up, holder: top && top.kind !== 'p' ? top : null };
      holdsParagraph();
      spans.push(s);
      if (s.holder) s.holder.kids.push(s);
      if (m[1] === '/') { s.end = s.openEnd; if (up) up.children.push(s); } else stack.push(s);
    }
  }
  if (stack.length) throw new Error('unclosed <w:p>, <w:tc> or <w:txbxContent>');
  let inTwins = 0;
  for (const [i, p] of spans.entries()) {
    inTwins += twins[i] ?? 0;
    p.twin = inTwins > 0;
    p.leaf = p.children.length === 0;
    p.segs = [];
    p.twinText = false;
    let pos = 0;
    let r = 0; // segs and ranges are both in xml order
    const mark = (/** @type {number} */ at) => {
      while (r < p.ranges.length && p.ranges[r][1] < at) r += 1;
      if (r < p.ranges.length && p.ranges[r][0] < at) p.twinText = true;
    };
    // The paragraph's own bytes: the gaps between its children. Nothing outside them is read, so paragraphs never rescan each other.
    // Within one gap it is not always linear: many unclosed `<w:tab `, `<w:br ` or `<w:cr ` before one `>` are quadratic (PRD D28).
    const gaps = [];
    let from = p.openEnd;
    if (p.end > p.openEnd) {
      for (const c of p.children) { gaps.push([from, c.start]); from = c.end; }
      gaps.push([from, p.end - '</w:p>'.length]);
    }
    gaps.forEach(([a, b], i) => {
      let skip = 0;
      let gap = xml.slice(a, b);
      if (i === 0) { // <w:pPr> comes first; its <w:tab> entries are tab stops, so the search starts after it
        PPR.lastIndex = 0;
        const open = PPR.exec(gap);
        const close = open ? gap.indexOf('</w:pPr>', open[0].length) : -1;
        if (close >= 0) skip = close + '</w:pPr>'.length;
      }
      gap = gap.slice(0, gap.lastIndexOf('>') + 1); // a `<w:t ` with no `>` after it would otherwise scan to the end each time
      OWN.lastIndex = skip;
      for (let m = OWN.exec(gap); m; m = OWN.exec(gap)) {
        if (m[1]?.endsWith('/>')) continue; // self-closed <w:t />: no text
        mark(a + m.index);
        if (m[1] !== undefined) {
          const inner = m.index + m[0].length;
          const close = gap.indexOf('</w:t>', inner);
          if (close < 0) throw new Error('unclosed <w:t>');
          const text = decode(gap.slice(inner, close));
          p.segs.push({ kind: 't', tagStart: a + m.index, innerStart: a + inner, innerEnd: a + close, a: pos, b: pos + text.length, text });
          pos += text.length;
          OWN.lastIndex = close + '</w:t>'.length;
        } else {
          p.segs.push({ kind: 'fixed', a: pos, b: pos + 1, text: m[0].startsWith('<w:tab') ? '\t' : '\n' });
          pos += 1;
        }
      }
    });
    p.text = p.segs.map((/** @type {Seg} */ s) => s.text).join('');
    // A cell or text box must end with a paragraph: its last one may go only if a paragraph sits right before it.
    const kids = p.holder ? p.holder.kids : [];
    const closing = kids[kids.length - 1] === p && (kids.length < 2 || kids[kids.length - 2] === 'tbl');
    p.mustStay = !closing ? null : p.holder.kind === 'tc' ? 'table cell' : 'text box';
    delete p.children; delete p.ranges; delete p.holder; delete p.up;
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
 * `tag` (a <w:t> opening tag) with one xml:space that says preserve. A correct one stays as written.
 * @param {string} tag
 */
function keepSpaces(tag) {
  ATTR.lastIndex = '<w:t'.length;
  for (let m = ATTR.exec(tag); m; m = ATTR.exec(tag)) {
    if (m[1] !== 'xml:space') continue;
    const value = m[0].search(/["']/); // the name holds no quote, so this is where the value starts
    if (m[0].slice(value + 1, -1) === 'preserve') return tag;
    return `${tag.slice(0, m.index + value)}"preserve"${tag.slice(ATTR.lastIndex)}`;
  }
  return tag.replace(/^<w:t/, '<w:t xml:space="preserve"');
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
  // the changed characters would be split between the copies (D30)
  if (p.twinText) throw new Error('paragraph holds text that Word saved twice: replace refused, change it in Word');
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
    if (/^\s|\s$/.test(text)) {
      out = `${out.slice(0, s.tagStart)}${keepSpaces(out.slice(s.tagStart, s.innerStart))}${out.slice(s.innerStart)}`;
    }
  }
  return out;
}

/**
 * The look of a paragraph: its own leading <w:pPr>, ended by depth (a tracked format change nests another one inside),
 * without what UNCOPIED names. '' if it has none, or if it never closes.
 * @param {string} body the paragraph after its opening tag
 */
function lookOf(body) {
  PPR.lastIndex = 0;
  if (!PPR.test(body)) return '';
  const start = PPR.lastIndex - '<w:pPr>'.length;
  let out = '';
  let from = start; // what is kept next starts here
  let depth = 0;
  let drop = 0; // depth of the element being left out; 0 outside one
  for (const t of tags(body, start)) {
    if (!t.close && !drop && UNCOPIED.has(t.name)) {
      out += body.slice(from, t.start);
      if (t.empty) from = t.end; else drop = depth + 1;
    }
    if (t.close) {
      if (depth === drop) { drop = 0; from = t.end; }
      depth -= 1;
    } else if (!t.empty) depth += 1;
    if (depth === 0) return t.name === 'w:pPr' && !drop ? out + body.slice(from, t.end) : '';
  }
  return '';
}

/** A new paragraph holding `text`, with the look of `ref` (lookOf). */
function newParagraph(xml, ref, text) {
  checkText(text);
  return `<w:p>${lookOf(xml.slice(ref.openEnd, ref.end))}<w:r><w:t xml:space="preserve">${encode(text)}</w:t></w:r></w:p>`;
}

/** @param {string} xml @param {Para} p @param {string} text */
export const insertAfter = (xml, p, text) => xml.slice(0, p.end) + newParagraph(xml, p, text) + xml.slice(p.end);
/** @param {string} xml @param {Para} p @param {string} text */
export const insertBefore = (xml, p, text) => xml.slice(0, p.start) + newParagraph(xml, p, text) + xml.slice(p.start);

/** @param {string} xml @param {Para} p */
export function deleteParagraph(xml, p) {
  if (/<w:sectPr/.test(xml.slice(p.start, p.end))) throw new Error('paragraph holds a section break: delete refused');
  if (p.mustStay) throw new Error(`last paragraph in a ${p.mustStay}: delete refused`);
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
