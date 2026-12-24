// borrowed-from: fwdloop src/docx.js@1ef038e1 (paragraph + <w:t> text scan, entity decoding).
// Adapted: paragraphs are found with a depth scan (a text box can nest a paragraph inside a paragraph),
// <w:pPr> is masked out (its <w:tab> entries are tab STOPS, not tab characters), and paragraphs are
// edited IN PLACE: only the characters that change are rewritten, and the raw XML around them
// (numeric entities such as &#8212; included) is kept byte for byte.
import { readZip, entryData } from './zip.js';
import { sha } from './merkle.js';
import { lcs } from './chunks.js';

export const DOC_XML = 'word/document.xml';

const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const ENTITY = /&(amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);/g;
/** @param {string} s */
const decode = (s) => s.replace(ENTITY, (_, e) => {
  if (e[0] !== '#') return ENT[e];
  const code = e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
  if (code > 0x10FFFF) throw new Error(`bad character reference in ${DOC_XML}`); // past Unicode: fromCodePoint cannot take it
  return String.fromCodePoint(code);
});
/** @param {string} s */
const encode = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

// Paragraphs, table cells, text box contents and nested tables, in one pass. `<w:tc(?=[\s>/])` does not match <w:tcPr>, nor <w:tbl...> <w:tblPr>.
// Also <mc:AlternateContent> and its branches, and <w:moveFrom> (moved away). Their `[^<>]*` never swallows a tag after them.
const TAG = /<w:p(?=[\s>/])[^>]*?(\/?)>|<\/w:p>|<w:tc(?=[\s>/])[^>]*>|<\/w:tc>|<w:tbl(?=[\s>/])[^>]*>|<w:txbxContent(?=[\s>/])[^>]*>|<\/w:txbxContent>|<mc:AlternateContent(?=[\s>/])[^<>]*>|<\/mc:AlternateContent>|<mc:(?:Choice|Fallback)(?=[\s>/])|<w:moveFrom(?=[\s>/])[^<>]*>|<\/w:moveFrom>/g;
// What one paragraph holds, searched in its own gaps only: a <w:t> opening tag (group 1), a tab, a line break, a non-breaking hyphen.
// A self-closed `<w:t />` matches here too and is skipped after the match: a regex that refused it would rescan it from every `<w:t `.
const OWN = /(<w:t(?:\s[^>]*)?>)|<w:tab(?=[\s/])[^>]*\/>|<w:(?:br|cr)(?=[\s/])[^>]*\/>|<w:noBreakHyphen(?=[\s/])[^<>]*\/>/g;
const PPR = /\s*<w:pPr>/y;
// One element tag: the name, then anything up to the `>`; a `>` inside a quoted value does not end it.
// The lookahead keeps the name from being split, so a tag with no end fails in linear time.
const ELEMENT = /<(\/?)([^\s<>\/!?"'=]+)(?=[\s\/>])[^<>"']*(?:(?:"[^"]*"|'[^']*')[^<>"']*)*>/y;
// One attribute, name="value". Sticky, one after the other: what a quoted value holds is never read as an attribute.
const ATTR = /\s+([^\s<>\/"'=]+)\s*=\s*(?:"[^"]*"|'[^']*')/y;
const TAG_END = /\s*\/?>/y;
// A doctype: quoted strings and an [internal subset], which has quoted strings, comments and instructions of its own. Each part has one way to match.
const DOCTYPE = /<!DOCTYPE[^[>"']*(?:(?:"[^"]*"|'[^']*'|\[[^\]"'<]*(?:(?:"[^"]*"|'[^']*'|<!--[^-]*(?:-(?!->)[^-]*)*-->|<\?[^?]*(?:\?(?!>)[^?]*)*\?>|<(?!!--|\?))[^\]"'<]*)*\])[^[>"']*)*>/y;
// A tracked change not yet accepted or rejected (ECMA-376 17.13.5, and Word 2010's co-authoring conflicts): no edit (D33).
const REVISION = /^(?:w:(?:ins|del|moveFrom|moveTo|(?:moveFrom|moveTo)Range(?:Start|End)|(?:pPr|rPr|sectPr|tblPr|tblPrEx|tblGrid|trPr|tcPr)Change|numberingChange|cellIns|cellDel|cellMerge|customXml(?:Ins|Del|MoveFrom|MoveTo)Range(?:Start|End))|w14:(?:conflictIns|conflictDel|customXmlConflict(?:Ins|Del)Range(?:Start|End)))$/;
// Plain text (D32) is a <w:t> in a <w:r>, with nothing but these between it and its paragraph. Anything else is special.
const CARRIES = new Set(['w:r', 'w:hyperlink', 'w:smartTag', 'w:sdt', 'w:sdtContent']);
// What `replace` may cross (D32): these, the property elements below with all they hold, and what is read as a tab, break
// or hyphen. Every other element in a paragraph, unknown names included, is a mark: something that is not text.
const HARMLESS = new Set([...CARRIES, 'w:t', 'w:proofErr', 'w:lastRenderedPageBreak', 'w:bookmarkStart', 'w:bookmarkEnd',
  'w:commentRangeStart', 'w:commentRangeEnd', 'w:commentReference', 'w:permStart', 'w:permEnd']);
const PROPS = new Set(['w:pPr', 'w:rPr', 'w:smartTagPr', 'w:sdtPr', 'w:sdtEndPr']);
// A content control (<w:sdt>) is a mere wrapper if its <w:sdtPr> holds nothing but these.
const WRAPPER_PR = new Set(['w:rPr', 'w:alias', 'w:tag', 'w:id', 'w:richText']);
// What `move` carries (D42): every element inside the paragraph, unknown means refused. LOOK is its properties: each brings
// all it holds, except a section break.
const LOOK = new Set(['w:pPr', 'w:rPr']);
const MOVABLE = new Set([...LOOK, 'w:r', 'w:t', 'w:tab', 'w:br', 'w:cr', 'w:noBreakHyphen', 'w:hyperlink',
  'w:bookmarkStart', 'w:bookmarkEnd', 'w:proofErr', 'w:lastRenderedPageBreak']);
// What may stand between a paragraph and a table without keeping them apart.
const UNSEEN = new Set(['w:bookmarkStart', 'w:bookmarkEnd', 'w:proofErr']);
const W_ID = /\sw:id\s*=\s*(?:"([^"]*)"|'([^']*)')/;
const FIELD_CHAR = /\sw:fldCharType\s*=\s*(?:"([^"]*)"|'([^']*)')/;
const SPECIAL = 'the change touches text that Word fills in or keeps in a special form (a field, a form box, an emoji): replace refused';
// The characters of the 'fixed' segments, as the refusal below names them.
const FIXED = { '\t': 'tab', '\n': 'line break', '-': 'non-breaking hyphen' };
const MARK = 'something that is not text (a check box, footnote mark, picture, symbol or equation) sits there: change the words on each side on its own, replace refused';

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
 * What an edit of `p` must know from the whole of document.xml. Read at edit time only: open() and the hashes never need it.
 * Throws if a tracked change is outstanding (D33). A stray close tag is ignored: refusing broken tags is D31's job.
 * @param {string} xml
 * @param {Para} p
 * @returns {{plain: Set<number>, marks: number[], before: boolean, after: boolean, cut: boolean, form: boolean, body: boolean}} plain: tagStart of every <w:t> of `p` that
 * replace may change, and of every tab, line break and non-breaking hyphen that sits in a run where replace may add a <w:t>. marks: the offsets in the text of `p`, in order, where something that is not text sits. before / after: the point right before / after `p` is inside a field or a special content control.
 * cut: deleting `p` would take only part of one. form: `p` holds a form piece (a content control that is not a mere
 * wrapper, a citation not counted, or an old-style form field), in a text box inside it too. body: `p` stands directly in w:body.
 */
function survey(xml, p) {
  /** @type {Set<number>} */ const plain = new Set();
  // Open elements. plain: it can hold plain text. form: a content control that is not a mere wrapper, cites: a citation. locked: inside a form one.
  const open = [{ name: '', plain: false, form: false, cites: false, locked: false, props: false }]; // props: inside a property element
  let form = false; // `p` holds a form piece
  /** @type {number[]} */ const marks = [];
  let pos = 0; // the text offset reached in `p`
  let seg = 0; // the next segment of `p`; tags and segments both come in document order
  const mark = () => { if (marks[marks.length - 1] !== pos) marks.push(pos); };
  let field = 0; // complex fields open here: begin ... end, over any number of paragraphs
  let stray = false; // `p` holds a field separator or end that has no begin
  let before = false;
  let after = false;
  let locked = false;
  let body = false;
  for (const t of tags(xml)) {
    const top = open[open.length - 1];
    if (t.start === p.start) { locked = top.locked || top.form; before = locked || field > 0; body = top.name === 'w:body'; }
    if (t.close) {
      if (top.name === t.name) {
        open.pop();
        const sdt = open[open.length - 1]; // at </w:sdtPr> all the control's properties are known
        if (t.name === 'w:sdtPr' && t.start >= p.start && t.start < p.end && sdt.form && !sdt.cites) form = true;
      }
    } else {
      if (REVISION.test(t.name)) throw new Error('the document has tracked changes that are not accepted or rejected yet: edit refused, settle them in Word first');
      const own = t.start >= p.start && t.start < p.end;
      if (own && t.start > p.start) {
        while (seg < p.segs.length && p.segs[seg].tagStart < t.start) pos = p.segs[seg++].b;
        if (!top.props && !PROPS.has(t.name) && !HARMLESS.has(t.name) && p.segs[seg]?.tagStart !== t.start) mark();
      }
      if (own && t.name === 'w:ffData') form = true;
      if (t.name === 'w:fldChar') {
        const m = FIELD_CHAR.exec(xml.slice(t.start, t.end));
        const type = m ? m[1] ?? m[2] : '';
        if (type === 'begin') field += 1;
        else if (type === 'end' && field) field -= 1;
        else if ((type !== 'separate' || !field) && own) { stray = true; plain.clear(); } // what came before may be a field result
      } else if (own && (t.name === 'w:t' || p.segs[seg]?.tagStart === t.start) && !field && top.name === 'w:r' && top.plain && !top.locked) plain.add(t.start);
      if (top.name === 'w:sdtPr' && !WRAPPER_PR.has(t.name)) {
        open[open.length - 2].form = true;
        if (t.name === 'w:citation') open[open.length - 2].cites = true;
        if (own) mark(); // such a control is not text, even with no words in it
      }
      if (!t.empty) {
        const carries = t.name === 'w:p' || (CARRIES.has(t.name) && top.plain && top.name !== 'w:r');
        open.push({ name: t.name, plain: carries, form: false, cites: false, locked: top.locked || top.form, props: top.props || PROPS.has(t.name) });
      }
    }
    if (t.end === p.end) after = locked || field > 0;
  }
  return { plain, marks, before, after, cut: before || after || stray, form, body };
}

/**
 * @typedef {object} Seg
 * @property {'t'|'fixed'} kind a <w:t> run text, or one tab / line break / non-breaking hyphen
 * @property {number} a start offset in the paragraph text
 * @property {number} b end offset in the paragraph text
 * @property {string} text
 * @property {number} tagStart xml offset of the element (<w:t, <w:tab, ...)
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
  /** @type {{first: number, branches: number, seen: boolean}[]} */ const alts = [];
  // Text moved away (<w:moveFrom>) is not read, like deleted text. Stray and unclosed tags are ignored too.
  /** @type {number[]} */ const openMoves = [];
  /** @type {[number, number][]} */ const moved = []; // closed ones, outermost only, in order
  /** @type {number[]} */ const twins = []; // +1 where a twin's paragraphs start, -1 after they end
  const holdsParagraph = () => {
    const alt = alts[alts.length - 1];
    if (alt && !alt.seen) { alt.seen = true; alt.branches += 1; }
  };
  const head = xml.slice(0, xml.lastIndexOf('>') + 1); // a `<w:p ` with no `>` after it would otherwise scan to the end each time
  TAG.lastIndex = 0;
  for (let m = TAG.exec(head); m; m = TAG.exec(head)) {
    const t = m[0];
    const top = stack[stack.length - 1];
    const up = !top ? null : top.kind === 'p' ? top : top.up;
    if (t === '</mc:AlternateContent>') {
      const alt = alts.pop();
      if (!alt) continue;
      if (!alt.branches) continue;
      holdsParagraph(); // the branch around it holds these paragraphs too
      if (alt.branches > 1) {
        twins[alt.first] = (twins[alt.first] ?? 0) + 1;
        twins[spans.length] = (twins[spans.length] ?? 0) - 1;
      }
    } else if (t.startsWith('<mc:AlternateContent')) {
      if (!t.endsWith('/>')) alts.push({ first: spans.length, branches: 0, seen: false });
    } else if (t.startsWith('<mc:')) { // Choice or Fallback: a new branch starts
      const alt = alts[alts.length - 1];
      if (alt) alt.seen = false;
    } else if (t.startsWith('<w:moveFrom')) {
      if (!t.endsWith('/>')) openMoves.push(m.index);
    } else if (t === '</w:moveFrom>') {
      const at = openMoves.pop();
      if (at === undefined) continue;
      while (moved.length && moved[moved.length - 1][0] > at) moved.pop();
      moved.push([at, m.index]);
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
      const s = { kind: 'p', start: m.index, openEnd: m.index + t.length, end: -1, children: [], up, holder: top && top.kind !== 'p' ? top : null };
      holdsParagraph();
      spans.push(s);
      if (s.holder) s.holder.kids.push(s);
      if (m[1] === '/') { s.end = s.openEnd; if (up) up.children.push(s); } else stack.push(s);
    }
  }
  if (stack.length) throw new Error('unclosed <w:p>, <w:tc> or <w:txbxContent>');
  const movedAway = (/** @type {number} */ at) => { // binary search: the ranges are apart and in order
    let lo = 0;
    let hi = moved.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (moved[mid][1] < at) lo = mid + 1; else hi = mid;
    }
    return lo < moved.length && moved[lo][0] < at;
  };
  let inTwins = 0;
  for (const [i, p] of spans.entries()) {
    inTwins += twins[i] ?? 0;
    p.twin = inTwins > 0;
    p.leaf = p.children.length === 0;
    p.segs = [];
    let pos = 0;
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
        if (m[1]?.endsWith('/>') || movedAway(a + m.index)) continue; // self-closed <w:t />: no text
        if (m[1] !== undefined) {
          const inner = m.index + m[0].length;
          const close = gap.indexOf('</w:t>', inner);
          if (close < 0) throw new Error('unclosed <w:t>');
          const text = decode(gap.slice(inner, close));
          p.segs.push({ kind: 't', tagStart: a + m.index, innerStart: a + inner, innerEnd: a + close, a: pos, b: pos + text.length, text });
          pos += text.length;
          OWN.lastIndex = close + '</w:t>'.length;
        } else {
          const text = m[0].startsWith('<w:tab') ? '\t' : m[0].startsWith('<w:noBreakHyphen') ? '-' : '\n';
          p.segs.push({ kind: 'fixed', tagStart: a + m.index, a: pos, b: pos + 1, text });
          pos += 1;
        }
      }
    });
    p.text = p.segs.map((/** @type {Seg} */ s) => s.text).join('');
    // A cell or text box must end with a paragraph: its last one may go only if a paragraph sits right before it.
    const kids = p.holder ? p.holder.kids : [];
    const closing = kids[kids.length - 1] === p && (kids.length < 2 || kids[kids.length - 2] === 'tbl');
    p.mustStay = !closing ? null : p.holder.kind === 'tc' ? 'table cell' : 'text box';
    delete p.children; delete p.holder; delete p.up;
  }
  return spans;
}

/**
 * Raw offsets inside an XML text for decoded offsets (a numeric entity counts as its decoded characters). The function
 * returned must be asked in rising order: it walks `raw` once. Offsets always sit on a character boundary because the
 * caller never splits a surrogate pair.
 * @param {string} raw
 */
function rawIndex(raw) {
  const entities = raw.matchAll(ENTITY); // matchAll clones the regex: decode() shares ENTITY and would reset its lastIndex
  let m = entities.next().value;
  let decoded = 0;
  let rawPos = 0;
  return (/** @type {number} */ k) => {
    while (m) {
      const plain = m.index - rawPos;
      if (decoded + plain >= k) break;
      decoded += plain + decode(m[0]).length;
      rawPos = m.index + m[0].length;
      m = entities.next().value;
    }
    return rawPos + (k - decoded);
  };
}

/**
 * Text an agent may write: no line break (v1), nothing XML cannot hold, no lone surrogate.
 * @param {unknown} text
 * @returns {asserts text is string}
 */
export function checkText(text) {
  if (typeof text !== 'string') throw new Error('new text must be a string');
  if (/[\n\r]/.test(text)) throw new Error('new text has a line break: not in v1');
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

/** New text as run content: the words in <w:t>, a <w:tab/> for each tab. @param {string} text */
const runText = (text) => text.split('\t')
  .map((x, i, all) => (x || all.length === 1 ? `<w:t xml:space="preserve">${encode(x)}</w:t>` : ''))
  .join('<w:tab/>');

// One word, or one character of anything else (a space, a mark, a tab). Chinese, Japanese and Thai write no spaces: one character each.
const WORD = /(?:(?![\p{sc=Han}\p{sc=Hiragana}\p{sc=Katakana}\p{sc=Thai}])[\p{L}\p{M}\p{N}_])+|[^]/gu;
const MAX_SLIDE = 64; // how far, each way, a change in repeated text is moved to find an allowed place

/** @typedef {{lo: number, hi: number, repl: string}} Change  `repl` goes where the old text from `lo` to `hi` was. */

/**
 * The tokens that stay, as [i, j] pairs: first as many words and marks as possible, then the spaces between them.
 * Counted alike, two spaces that match by chance would outweigh one word that stayed.
 * @param {string[]} a
 * @param {string[]} b
 */
function matches(a, b) {
  const solid = (/** @type {string[]} */ list) => list.flatMap((t, i) => (/\S/.test(t) ? [i] : []));
  const ia = solid(a);
  const ib = solid(b);
  const words = lcs(ia.map((i) => a[i]), ib.map((i) => b[i])).map(([i, j]) => [ia[i], ib[j]]);
  /** @type {number[][]} */ const out = [];
  let i = 0; let j = 0;
  for (const [mi, mj] of [...words, [a.length, b.length]]) {
    for (const [x, y] of lcs(a.slice(i, mi), b.slice(j, mj))) out.push([i + x, j + y]);
    if (mi < a.length) out.push([mi, mj]);
    i = mi + 1; j = mj + 1;
  }
  return out;
}

/**
 * The separate changes that turn `old` into `next`, left to right. Words are compared (lcs); inside each changed
 * stretch the common prefix and suffix are left out. A paragraph too long for lcs gives one change.
 * @param {string} old
 * @param {string} next
 * @param {number} at where `old` starts in the paragraph text
 * @returns {Change[]}
 */
function compare(old, next, at) {
  const a = old.match(WORD) ?? [];
  const b = next.match(WORD) ?? [];
  let pre = 0;
  while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre += 1;
  let suf = 0;
  while (suf < a.length - pre && suf < b.length - pre && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf += 1;
  const same = matches(a.slice(pre, a.length - suf), b.slice(pre, b.length - suf)).map(([i, j]) => [i + pre, j + pre]);
  /** @type {Change[]} */ const out = [];
  let i = pre; let j = pre;
  let pos = at + a.slice(0, pre).join('').length;
  for (const [mi, mj] of [...same, [a.length - suf, b.length - suf]]) {
    const was = a.slice(i, mi).join('');
    const now = b.slice(j, mj).join('');
    if (was !== now) {
      let l = 0;
      while (l < was.length && l < now.length && was[l] === now[l]) l += 1;
      if (l > 0 && /[\uD800-\uDBFF]/.test(was[l - 1]) && l < was.length) l -= 1; // never split a surrogate pair
      let r = 0;
      while (r < was.length - l && r < now.length - l && was[was.length - 1 - r] === now[now.length - 1 - r]) r += 1;
      if (r > 0 && /[\uDC00-\uDFFF]/.test(was[was.length - r])) r -= 1;
      out.push({ lo: pos + l, hi: pos + was.length - r, repl: now.slice(l, now.length - r) });
    }
    pos += was.length + (a[mi] ?? '').length;
    i = mi + 1; j = mj + 1;
  }
  return out;
}

const FIXED_WEIGHT = 1e5; // one tab kept outweighs every word lcs can compare

/**
 * The refusal for a `next` that cannot hold the paragraph's tabs, line breaks and non-breaking hyphens in order:
 * which are missing and by how much, or, when there are enough of each, that the order is wrong.
 * @param {string[]} had their characters, in the paragraph's order
 * @param {string} next
 */
function fixedRefusal(had, next) {
  const count = (/** @type {string[]} */ list, /** @type {string} */ c) => list.filter((x) => x === c).length;
  const now = [...next];
  const mine = Object.entries(FIXED).filter(([c]) => had.includes(c))
    .map(([c, name]) => ({ name, shown: c === '-' ? `${name} "-"` : name, was: count(had, c), is: count(now, c) }));
  const short = mine.filter((k) => k.is < k.was).map((k) => `a ${k.shown} (the paragraph has ${k.was}, the new text ${k.is})`);
  if (short.length) return `edit removes ${short.join(' and ')}: all of them must stay, in order: not in v1`;
  return `edit moves a ${mine.map((k) => k.name).join(' or ')}: all of them must stay, in the paragraph's order: not in v1`;
}

/**
 * Which tab, line break or "-" of `next` is each tab, line break and non-breaking hyphen of `p`, as [old offset, new
 * offset] pairs. `next` may hold more of them (new tabs): of the ways to pair, the one that keeps the most words
 * between the same two, and on a tie the earliest in `next`. Too long for lcs: the earliest. Throws if one is gone.
 * @param {Para} p
 * @param {string} next
 * @returns {number[][]}
 */
function pairFixed(p, next) {
  const fixed = p.segs.filter((s) => s.kind === 'fixed');
  let from = 0;
  const earliest = fixed.map((s) => {
    const at = next.indexOf(s.text, from);
    if (at < 0) throw new Error(fixedRefusal(fixed.map((x) => x.text), next));
    from = at + 1;
    return [s.a, at];
  });
  const kinds = new Set(fixed.map((s) => s.text));
  if ([...next].filter((c) => kinds.has(c)).length === fixed.length) return earliest; // no other way
  // the words and marks of each, with where each starts; spaces say nothing about which tab is which
  const tokens = (/** @type {string} */ text) => [...text.matchAll(WORD)].filter((m) => /\S/.test(m[0]) || kinds.has(m[0]));
  const a = tokens(p.text);
  const b = tokens(next);
  const stays = new Set(fixed.map((s) => s.a));
  const weight = a.map((m) => (stays.has(m.index) ? FIXED_WEIGHT : 1));
  const pairs = lcs(a.map((m) => m[0]), b.map((m) => m[0]), weight).filter(([i]) => stays.has(a[i].index)).map(([i, j]) => [a[i].index, b[j].index]);
  return pairs.length === fixed.length ? pairs : earliest;
}

/**
 * The changes of a whole paragraph. Tabs, line breaks and non-breaking hyphens already in it can be neither removed nor
 * moved, so they are paired with their places in the new text first (pairFixed) and only what lies between them is
 * compared. A tab the new text has besides those is new text.
 * @param {Para} p
 * @param {string} next
 */
function changesOf(p, next) {
  let at = 0;
  let from = 0;
  return [...pairFixed(p, next), [p.text.length, next.length]].flatMap(([a, b]) => {
    const found = compare(p.text.slice(at, a), next.slice(from, b), at);
    at = a + 1;
    from = b + 1;
    return found;
  });
}

/**
 * Where a change can sit. In repeated text an insertion or a removal gives the same result at several places:
 * the one compare() chose comes first, then those to its left, then to its right. A replacement has one place.
 * @param {string} old
 * @param {Change} c
 * @param {number} min
 * @param {number} max
 */
function* places(old, c, min, max) {
  yield c;
  if (c.lo < c.hi && c.repl) return;
  for (const step of [-1, 1]) {
    let { lo, hi, repl } = c;
    for (let n = 0; n < MAX_SLIDE; n += 1) {
      if (step < 0) {
        if (lo <= min || old[lo - 1] !== (repl ? repl[repl.length - 1] : old[hi - 1])) break;
        if (repl) repl = old[lo - 1] + repl.slice(0, -1);
      } else {
        if (hi >= max || old[hi] !== (repl ? repl[0] : old[lo])) break;
        if (repl) repl = repl.slice(1) + old[lo];
      }
      lo += step; hi += step;
      if (!/[\uDC00-\uDFFF]/.test(`${old[lo] ?? ''}${old[hi] ?? ''}`)) yield { lo, hi, repl };
    }
  }
}

/**
 * The first index of the sorted `list` whose key is at least `k`.
 * @template T
 * @param {T[]} list
 * @param {number} k
 * @param {(x: T) => number} key
 */
function firstFrom(list, k, key) {
  let lo = 0;
  let hi = list.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (key(list[mid]) < k) lo = mid + 1; else hi = mid;
  }
  return lo;
}

/**
 * May this one change be made, and which run takes its new characters?
 * @param {Para} p
 * @param {Set<number>} plain from survey()
 * @param {number[]} marks from survey()
 * @param {Change} change
 * @returns {string | (Change & {into: Seg, around: Seg[]})} the reason to refuse, or the change with `into`: a plain <w:t>,
 * or a tab, line break or hyphen beside which a new <w:t> goes. around: the segments that touch the change.
 */
function fit(p, plain, marks, change) {
  const { lo, hi } = change;
  /** @type {Seg[]} */ const around = [];
  for (let i = firstFrom(p.segs, lo, (s) => s.b); i < p.segs.length && p.segs[i].a <= hi; i += 1) around.push(p.segs[i]);
  const ok = (/** @type {Seg} */ s) => plain.has(s.tagStart);
  // only a place that places() slid to can cover one, and replaceText reports the reason of the first place alone
  if (around.some((s) => s.kind === 'fixed' && s.a >= lo && s.b <= hi)) return 'covers a tab, line break or hyphen';
  // no special character may be removed, and none may be written between two of them
  if (around.some((s) => s.kind === 't' && s.a < hi && s.b > lo && s.b > s.a && !ok(s))) return SPECIAL;
  // nothing that is not text may be reached across; new characters exactly at it, between plain ones, have no side
  const mark = marks[firstFrom(marks, lo, (m) => m)];
  const plainLeft = (/** @type {Seg} */ s) => s.a < lo && lo <= s.b && ok(s);
  const plainRight = (/** @type {Seg} */ s) => s.a <= lo && lo < s.b && ok(s);
  const text = around.filter((s) => s.kind === 't');
  if (marks[firstFrom(marks, lo + 1, (m) => m)] < hi || (lo === hi && mark === lo && text.some(plainLeft) && text.some(plainRight))) return MARK;
  // This <w:t> takes the new characters: the plain one holding position lo, else (on a border) the plain one ending at lo.
  const near = text.filter((s) => s.a <= lo && lo <= s.b && ok(s));
  /** @type {Seg|undefined} */ let into = near.find((s) => lo < s.b) ?? near[0];
  if (!into) { // no <w:t> borders the spot: a new one goes beside the tab, break or hyphen there, after it if there is one before
    if (mark === lo && around.some(plainLeft) && around.some(plainRight)) return MARK;
    into = around.find((s) => s.kind === 'fixed' && (s.b === lo || s.a === lo) && ok(s));
  }
  return into ? { ...change, into, around } : SPECIAL;
}

/**
 * Replace a paragraph's text in place. Each separate change is checked and written on its own: its new characters
 * land in the run where it starts (beside a tab, line break or hyphen, in a new <w:t> in that one's run), so unchanged
 * words keep their run, their formatting and their original XML spelling. A tab in new text is written as <w:tab/>
 * in that run. All changes are made, or none.
 * @param {string} xml
 * @param {Para} p
 * @param {string} next
 * @returns {string} the new document.xml
 */
export function replaceText(xml, p, next) {
  const { plain, marks, after } = survey(xml, p);
  if (!p.leaf) throw new Error('paragraph holds a text box: edit refused');
  if (typeof next !== 'string') throw new Error('new text must be a string');
  const old = p.text;
  if (old === next) return xml;
  if (!p.segs.length) {
    checkText(next);
    if (after) throw new Error(SPECIAL); // the new run would go at the end of the paragraph
    const run = `<w:r>${runText(next)}</w:r>`;
    return p.end === p.openEnd
      ? `${xml.slice(0, p.start)}${xml.slice(p.start, p.openEnd - 2)}>${run}</w:p>${xml.slice(p.end)}`
      : `${xml.slice(0, p.end - 6)}${run}${xml.slice(p.end - 6)}`;
  }
  const changes = changesOf(p, next);
  let min = 0;
  const fitted = changes.map((c, i) => {
    checkText(c.repl); // a line break may stay where it is, but cannot be written
    let why = '';
    for (const at of places(old, c, min, changes[i + 1]?.lo ?? old.length)) {
      const got = fit(p, plain, marks, at);
      if (typeof got !== 'string') { min = got.hi; return got; }
      why ||= got;
    }
    throw new Error(why);
  });

  /** @type {[number, number, string][]} */ const splices = []; // [from, to, new xml], offsets into `xml`
  /** @type {Map<Seg, Change[]>} */ const cuts = new Map(); // per <w:t>, offsets into its own text, left to right
  for (const { lo, hi, repl, into, around } of fitted) {
    if (into.kind === 'fixed') {
      const at = into.b === lo ? xml.indexOf('>', into.tagStart) + 1 : into.tagStart;
      splices.push([at, at, runText(repl)]);
      continue;
    }
    for (const s of around) {
      if (s.kind !== 't' || (s !== into && !(s.a < hi && s.b > lo))) continue;
      const own = (/** @type {number} */ k) => Math.max(s.a, Math.min(s.b, k)) - s.a;
      const list = cuts.get(s) ?? [];
      list.push({ lo: own(lo), hi: own(hi), repl: s === into ? repl : '' });
      cuts.set(s, list);
    }
  }
  for (const [s, list] of cuts) {
    const tagStart = s.tagStart; const innerStart = /** @type {number} */ (s.innerStart); const innerEnd = /** @type {number} */ (s.innerEnd);
    const raw = xml.slice(innerStart, innerEnd);
    const at = rawIndex(raw);
    const pieces = ['']; // the new content of this <w:t>, cut where a tab is written
    let from = 0;
    for (const c of list) {
      const [head, ...rest] = c.repl.split('\t').map(encode);
      pieces[pieces.length - 1] += raw.slice(from, at(c.lo)) + head;
      pieces.push(...rest);
      from = at(c.hi);
    }
    pieces[pieces.length - 1] += raw.slice(from);
    const tag = xml.slice(tagStart, innerStart);
    splices.push([tagStart, innerEnd + '</w:t>'.length, pieces.map((x, i) => {
      if (!x && pieces.length > 1) return ''; // no empty <w:t> beside a new tab
      const open = i ? '<w:t xml:space="preserve">' : tag;
      return `${/^\s|\s$/.test(decode(x)) ? keepSpaces(open) : open}${x}</w:t>`;
    }).join('<w:tab/>')]);
  }
  splices.sort((x, y) => x[0] - y[0] || x[1] - y[1]);
  const out = [];
  let done = 0;
  for (const [from, to, str] of splices) {
    out.push(xml.slice(done, from), str);
    done = to;
  }
  out.push(xml.slice(done));
  return out.join('');
}

/**
 * The look of a paragraph: its own leading <w:pPr>, ended by depth, without its section break. '' if it has none, or if it never closes.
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
    if (!t.close && !drop && t.name === 'w:sectPr') {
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
  return `<w:p>${lookOf(xml.slice(ref.openEnd, ref.end))}<w:r>${runText(text)}</w:r></w:p>`;
}

/** @param {string} xml @param {Para} p @param {string} text @param {'before'|'after'} side */
function insert(xml, p, text, side) {
  if (survey(xml, p)[side]) throw new Error('the new paragraph would land inside a field or a special content control: insert refused');
  const at = side === 'after' ? p.end : p.start;
  return xml.slice(0, at) + newParagraph(xml, p, text) + xml.slice(at);
}

/** @param {string} xml @param {Para} p @param {string} text */
export const insertAfter = (xml, p, text) => insert(xml, p, text, 'after');
/** @param {string} xml @param {Para} p @param {string} text */
export const insertBefore = (xml, p, text) => insert(xml, p, text, 'before');

/**
 * The first element inside `p` that `move` does not carry (D42), or '' when it carries them all. A bookmark must begin and end in `p`.
 * @param {string} xml
 * @param {Para} p
 */
function unmovable(xml, p) {
  /** @type {Set<string>} */ const marks = new Set(); // the w:id of each bookmark begun and not yet ended
  let look = 0; // depth inside a property element
  for (const t of tags(xml, p.openEnd)) {
    if (t.start >= p.end) break;
    if (t.close) { if (look) look -= 1; continue; }
    if (look ? t.name === 'w:sectPr' : !MOVABLE.has(t.name)) return t.name;
    if (!t.empty && (look || LOOK.has(t.name))) look += 1;
    if (t.name === 'w:bookmarkStart' || t.name === 'w:bookmarkEnd') {
      const m = W_ID.exec(xml.slice(t.start, t.end));
      const id = m ? m[1] ?? m[2] : '';
      if (t.name === 'w:bookmarkStart') marks.add(id);
      else if (!marks.delete(id)) return `${t.name} without its start`;
    }
  }
  return marks.size ? 'w:bookmarkStart without its end' : '';
}

/**
 * Why `p`, standing in the body, must stay where it is for the sake of a table before it, or ''. Word shows two tables that
 * touch as one, and a body does not end in a table.
 * @param {string} xml
 * @param {Para} p
 */
function holdsTable(xml, p) {
  let prev; let next;
  for (const t of tags(xml)) {
    if (UNSEEN.has(t.name) || (t.start >= p.start && t.start < p.end)) continue;
    if (t.start >= p.end) { next = t; break; }
    prev = t;
  }
  if (!prev?.close || prev.name !== 'w:tbl') return '';
  if (next?.name === 'w:tbl') return 'keeps two tables apart';
  return next?.name === 'w:sectPr' || next?.name === 'w:body' ? 'is the last paragraph after a table' : '';
}

/**
 * Move `p`, byte for byte, right after or before `ref` (D42). Returns the two cuts of `xml` that do it, in rising order:
 * [from, to, new xml].
 * @param {string} xml
 * @param {Para} p
 * @param {Para} ref
 * @param {'before'|'after'} side
 * @returns {[number, number, string][]}
 */
export function moveParagraph(xml, p, ref, side) {
  const own = survey(xml, p);
  const there = survey(xml, ref);
  if (!own.body || !there.body) throw new Error(`move refused: the ${own.body ? 'anchor' : 'paragraph'} is not directly in the body of the document (it is in a table, text box, content control or the like): move it in Word`);
  const found = unmovable(xml, p);
  if (found) throw new Error(`move refused: the paragraph holds ${found}: move it in Word`);
  if (own.cut) throw new Error('move refused: the paragraph is part of a field that spans paragraphs: move it in Word');
  if (there[side]) throw new Error('move refused: the paragraph would land inside a field that spans paragraphs: move it in Word');
  const holds = holdsTable(xml, p);
  if (holds) throw new Error(`move refused: the paragraph ${holds}: move it in Word`);
  const at = side === 'after' ? ref.end : ref.start;
  /** @type {[number, number, string]} */ const put = [at, at, xml.slice(p.start, p.end)];
  /** @type {[number, number, string]} */ const cut = [p.start, p.end, ''];
  return at <= p.start ? [put, cut] : [cut, put];
}

/** @param {string} xml @param {Para} p */
export function deleteParagraph(xml, p) {
  const { cut, form } = survey(xml, p);
  if (cut) throw new Error('paragraph is part of a field or a special content control: delete refused');
  if (form) throw new Error('paragraph holds a form piece (a date picker, check box, drop-down, fill-in box or the like): delete refused, remove it in Word');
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
