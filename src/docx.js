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

// What is read as one character of text, when self-closed.
const FIXED_TAGS = new Map([['w:tab', '\t'], ['w:br', '\n'], ['w:cr', '\n'], ['w:noBreakHyphen', '-']]);
const END_T = /<\/w:t\s*>/g;
// One element tag: the name, then anything up to the `>`; a `>` inside a quoted value does not end it, a `<` there is broken.
// The lookahead keeps the name from being split, so a tag with no end fails in linear time.
const ELEMENT = /<(\/?)([^\s<>\/!?"'=]+)(?=[\s\/>])[^<>"']*(?:(?:"[^"<]*"|'[^'<]*')[^<>"']*)*>/y;
// An opening tag ELEMENT refuses (a stray quote, a `<` in a value), for reading a broken document only (D31): it ends at its
// first `>`. Only for names that change the text read or whether the document opens. What may stand in a paragraph does not
// run over a `<` that no quote opened, so it never swallows the tag after it. `()`: never a closing tag.
const LOOSE = /<()(w:(?:p|tc|txbxContent)(?=[\s\/])|w:(?:t|tab|br|cr|noBreakHyphen)(?=[\s\/])(?![^<>"']*<))[^>]*>/y;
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
// Our own marks, which alone do not block (D44): a <w:ins> or <w:del> by "<actor> (bareoffice)", where bareoffice writes
// them: around runs inside a paragraph, or on its paragraph mark.
const OURS = ' (bareoffice)';
const AUTHOR = /\sw:author\s*=\s*(?:"([^"]*)"|'([^']*)')/;
const HOLDS_MARKS = new Set(['w:p', 'w:hyperlink', 'w:smartTag', 'w:sdtContent']);
const WAITS = 'the paragraph has an earlier tracked change made by bareoffice, waiting to be accepted or rejected in Word: edit refused; other paragraphs can be edited';
const JOINS = 'the new place follows a paragraph whose end is a change waiting to be accepted or rejected in Word, and rejecting it would join the two: refused; choose another place';
const STRUCK_ABOVE = 'the paragraph above is struck out and waits to be accepted or rejected in Word, and no paragraph follows this one: refused';
const IN_WORD = 'Track Changes is on:';
const NOT_XML = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;
const FIELD_CHAR = /\sw:fldCharType\s*=\s*(?:"([^"]*)"|'([^']*)')/;
const SPECIAL = 'the change touches text that Word fills in or keeps in a special form (a field, a form box, an emoji): replace refused';
// The characters of the 'fixed' segments, as the refusal below names them.
const FIXED = { '\t': 'tab', '\n': 'line break', '-': 'non-breaking hyphen' };
const MARK = 'something that is not text (a check box, footnote mark, picture, symbol or equation) sits there: change the words on each side on its own, replace refused';

/**
 * Every element tag of `xml` from offset `from` on. Comments, CDATA, processing instructions and a doctype are skipped.
 * Throws on markup that is not well formed (no end, a `<` in a value), unless `lenient`: then a tag is read as LOOSE
 * reads it, or else its `<` is passed over.
 * @param {string} xml
 * @param {number} [from]
 * @param {boolean} [lenient]
 */
function* tags(xml, from = 0, lenient = false) {
  /** @type {Set<string>} */ const endless = new Set(); // ends looked for in vain: looking again each time would be quadratic
  const lastEnd = lenient ? xml.lastIndexOf('>') : -1; // past it LOOSE has nothing to find, and would scan to the end each time
  let i = xml.indexOf('<', from);
  while (i >= 0) {
    let after = -1;
    /** @type {RegExpExecArray|null} */ let m = null;
    const c = xml[i + 1];
    if (c !== '!' && c !== '?') {
      ELEMENT.lastIndex = LOOSE.lastIndex = i;
      m = ELEMENT.exec(xml) ?? (i < lastEnd ? LOOSE.exec(xml) : null);
      if (m) after = i + m[0].length;
    } else if (xml.startsWith('<!DOCTYPE', i)) {
      DOCTYPE.lastIndex = i;
      if (!endless.has('<!DOCTYPE') && DOCTYPE.test(xml)) after = DOCTYPE.lastIndex;
      else endless.add('<!DOCTYPE');
    } else {
      const [open, close] = c === '?' ? ['<?', '?>'] : xml[i + 2] === '-' ? ['<!--', '-->'] : ['<![CDATA[', ']]>'];
      if (xml.startsWith(open, i) && !endless.has(close)) {
        const at = xml.indexOf(close, i + open.length);
        if (at < 0) endless.add(close); else after = at + close.length;
      }
    }
    if (after < 0) {
      if (!lenient) throw new Error('broken markup in word/document.xml');
      after = i + 1;
    } else if (m) yield { name: m[2], close: m[1] === '/', empty: m[0].endsWith('/>'), start: i, end: after };
    i = xml.indexOf('<', after);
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
 * Throws if a tracked change that is not ours is outstanding (D33, D44). A stray close tag is ignored: refusing broken tags is D31's job.
 * @param {string} xml
 * @param {Para} p
 * @returns {{plain: Set<number>, marks: number[], before: boolean, after: boolean, cut: boolean, form: boolean, body: boolean,
 *   waits: boolean, marked: boolean, joins: {before: boolean, after: boolean}, next: string, struckAbove: boolean, nextId: number}} plain: tagStart of every <w:t> of `p` that
 * replace may change, and of every tab, line break and non-breaking hyphen that sits in a run where replace may add a <w:t>. marks: the offsets in the text of `p`, in order, where something that is not text sits. before / after: the point right before / after `p` is inside a field or a special content control.
 * cut: deleting `p` would take only part of one. form: `p` holds a form piece (a content control that is not a mere
 * wrapper, a citation not counted, or an old-style form field), in a text box inside it too. body: `p` stands directly in w:body.
 * Of our own marks (D44): waits: `p` holds one, on its words or its paragraph mark. marked: its paragraph mark is one.
 * joins: a paragraph without marks put right before / after `p` would get the words of the one above it on Reject All.
 * next: the first tag after `p` that says what follows it ('w:p', '/w:tc', ...). struckAbove: the paragraph right above `p` is
 * struck out, and no paragraph follows `p`. nextId: a w:id no mark of ours has.
 */
function survey(xml, p) {
  /** @type {Set<number>} */ const plain = new Set();
  // Open elements. plain: it can hold plain text. form: a content control that is not a mere wrapper, cites: a citation. locked: inside a form one.
  // props: inside a property element. para: the paragraph around it (itself for a w:p). ins: inside one of our insertions.
  // A paragraph also gets mark ('w:ins' or 'w:del' on its paragraph mark), added (holds inserted words) and kept (holds
  // others); what contains one gets `above`, about the paragraph just closed, until a table starts.
  /** @type {any[]} */ const open = [{ name: '', plain: false, form: false, cites: false, locked: false, props: false, para: null, ins: false }];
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
  let waits = false;
  let nextId = 0;
  let next = '';
  /** @type {any} */ let prev; // the paragraph right above `p`
  /** @type {any} */ let self; // `p`, once it is closed
  for (const t of tags(xml)) {
    const top = open[open.length - 1];
    if (t.start === p.start) { locked = top.locked || top.form; before = locked || field > 0; body = top.name === 'w:body'; prev = top.above; }
    if (!next && t.start >= p.end && !UNSEEN.has(t.name)) next = `${t.close ? '/' : ''}${t.name}`;
    if (t.close) {
      if (top.name === t.name) {
        open.pop();
        if (t.name === 'w:p') {
          const around = open[open.length - 1];
          around.above = { mark: top.mark, joins: top.mark === 'w:ins' && (!!around.above?.joins || !top.added || !!top.kept) };
          if (t.end === p.end) self = around.above;
        }
        const sdt = open[open.length - 1]; // at </w:sdtPr> all the control's properties are known
        if (t.name === 'w:sdtPr' && t.start >= p.start && t.start < p.end && sdt.form && !sdt.cites) form = true;
      }
    } else {
      let ins = top.ins;
      if (REVISION.test(t.name)) {
        const tag = xml.slice(t.start, t.end);
        const author = AUTHOR.exec(tag);
        const onMark = top.name === 'w:rPr' && open[open.length - 2].name === 'w:pPr';
        if (!(t.name === 'w:ins' || t.name === 'w:del') || !top.para || !(onMark || HOLDS_MARKS.has(top.name))
          || !decode(author?.[1] ?? author?.[2] ?? '').endsWith(OURS)) {
          throw new Error('the document has tracked changes that are not accepted or rejected yet: edit refused, settle them in Word first');
        }
        const id = W_ID.exec(tag);
        nextId = Math.max(nextId, Number(id?.[1] ?? id?.[2] ?? 0) + 1 || 0);
        if (t.start >= p.start && t.start < p.end) waits = true;
        if (onMark) top.para.mark = t.name;
        else if (t.name === 'w:ins') { ins = true; top.para.added = true; }
      } else if (t.name === 'w:r' && top.para && !ins) top.para.kept = true;
      if (t.name === 'w:tbl') top.above = undefined; // nothing joins across a table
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
        const entry = { name: t.name, plain: carries, form: false, cites: false, locked: top.locked || top.form, props: top.props || PROPS.has(t.name), para: top.para, ins };
        if (t.name === 'w:p') entry.para = entry;
        open.push(entry);
      } else if (t.name === 'w:p') {
        top.above = undefined;
        if (t.end === p.end) self = { joins: false };
      }
    }
    if (t.end === p.end) after = locked || field > 0;
  }
  return {
    plain, marks, before, after, cut: before || after || stray, form, body, waits, marked: !!self?.mark,
    joins: { before: !!prev?.joins, after: !!self?.joins }, next, struckAbove: prev?.mark === 'w:del' && next !== 'w:p', nextId,
  };
}

/**
 * Is Track Changes switched on in this document (D44)? `w:trackRevisions` in word/settings.xml, unless its w:val says
 * no; no settings part means off. Throws if the part cannot be read.
 * @param {import('./zip.js').Zip} zip
 */
export function tracksChanges(zip) {
  const entry = zip.entries.find((e) => e.name === 'word/settings.xml');
  if (!entry) return false;
  try {
    const xml = entryData(entry).toString('utf8');
    for (const t of tags(xml)) {
      if (!t.close && t.name === 'w:trackRevisions') return !/\sw:val\s*=\s*(["'])(?:false|0|off)\1/.test(xml.slice(t.start, t.end));
    }
    return false;
  } catch {
    throw new Error('word/settings.xml cannot be read, so it is not known whether Track Changes is on: edit refused');
  }
}

/**
 * The writer of our marks: each call gives one `<w:ins>` or `<w:del>`, around `inner` or, without it, for a paragraph mark.
 * @param {{author: string, date: string}} by author: the actor's name; date: UTC to the second
 * @param {number} id the first w:id to use
 * @returns {(name: 'ins'|'del', inner?: string) => string}
 */
function marker(by, id) {
  if (NOT_XML.test(by.author)) throw new Error('the actor name has a character XML cannot hold: edit refused');
  const who = `w:author="${encode(by.author + OURS).replace(/"/g, '&quot;')}" w:date="${by.date}"`;
  return (name, inner) => {
    const head = `<w:${name} w:id="${id++}" ${who}`;
    return inner === undefined ? `${head}/>` : `${head}>${inner}</w:${name}>`;
  };
}

/**
 * The runs inside `p`: where each starts, where its opening tag ends, where its content starts (after its w:rPr) and ends.
 * @param {string} xml
 * @param {Para} p
 */
function runsOf(xml, p) {
  /** @type {{name: string, start: number, openEnd: number, body: number, close: number, end: number}[]} */ const out = [];
  /** @type {typeof out} */ const open = [];
  for (const t of tags(xml, p.openEnd)) {
    if (t.start >= p.end) break;
    const top = open[open.length - 1];
    if (t.close) {
      const x = open.pop();
      if (x?.name === 'w:r') out.push({ ...x, close: t.start, end: t.end });
      else if (x?.name === 'w:rPr' && open[open.length - 1]?.name === 'w:r') open[open.length - 1].body = t.end;
    } else if (!t.empty) open.push({ name: t.name, start: t.start, openEnd: t.end, body: t.end, close: 0, end: 0 });
    else if (t.name === 'w:rPr' && top?.name === 'w:r') top.body = t.end;
  }
  return out;
}

/** `xml` with each [from, to, new xml] of `cuts` made; they come in rising order and none reaches into the next. @param {string} xml @param {[number, number, string][]} cuts */
export function splice(xml, cuts) {
  const out = [];
  let done = 0;
  for (const [from, to, put] of cuts) {
    out.push(xml.slice(done, from), put);
    done = to;
  }
  out.push(xml.slice(done));
  return out.join('');
}

/**
 * `xml` with the marks of a replace: each swap puts `parts` where `from`..`to` was, inside its run. A run is cut into as
 * many as it takes, each with the same look: what stays in a plain run, what goes inside <w:del>, what comes inside <w:ins>.
 * @param {string} xml
 * @param {Para} p
 * @param {[number, number, [''|'ins'|'del', string][]][]} swaps in rising order
 * @param {ReturnType<typeof marker>} mark
 */
function markRuns(xml, p, swaps, mark) {
  /** @type {[number, number, string][]} */ const cuts = [];
  for (const run of runsOf(xml, p).sort((a, b) => a.start - b.start)) {
    const own = swaps.filter(([from, to]) => from >= run.body && to <= run.close);
    if (!own.length) continue;
    /** @type {[''|'ins'|'del', string][]} */ const groups = [];
    const add = (/** @type {''|'ins'|'del'} */ kind, /** @type {string} */ inner) => {
      const last = groups[groups.length - 1];
      if (last?.[0] === kind) last[1] += inner; else if (inner.trim()) groups.push([kind, inner]);
    };
    let done = run.body;
    for (const [from, to, parts] of own) {
      add('', xml.slice(done, from));
      for (const [kind, inner] of parts) add(kind, inner);
      done = to;
    }
    add('', xml.slice(done, run.close));
    const head = xml.slice(run.start, run.body);
    cuts.push([run.start, run.end, groups.map(([kind, inner]) => (kind ? mark(kind, `${head}${inner}</w:r>`) : `${head}${inner}</w:r>`)).join('')]);
  }
  return splice(xml, cuts);
}

/**
 * The changes inside one <w:t>, widened to whole words, so that a mark strikes out and adds words, not letters. What is
 * widened over stays within this <w:t>, so it keeps its look when accepted. Changes that then overlap become one.
 * @param {string} text the old text of the <w:t>
 * @param {Change[]} list left to right
 */
function wholeWords(text, list) {
  // only the two characters on each side are looked at, so a long <w:t> with many changes stays quick
  const joined = (/** @type {number} */ k, /** @type {string} */ right) => ENDS_IN_WORD.test(text.slice(Math.max(0, k - 2), k)) && STARTS_IN_WORD.test(right);
  const split = (/** @type {number} */ k) => joined(k, text.slice(k, k + 2)) || /^[\uDC00-\uDFFF]/.test(text.slice(k, k + 1));
  const widen = (/** @type {Change} */ c) => {
    let { lo, hi } = c;
    // at the change itself the boundary must be one in the old text and in the new
    if (joined(lo, (c.repl + text.slice(hi, hi + 2)).slice(0, 2))) lo -= 1;
    while (lo > 0 && split(lo)) lo -= 1;
    if (ENDS_IN_WORD.test((text.slice(Math.max(0, c.lo - 2), c.lo) + c.repl).slice(-2)) && STARTS_IN_WORD.test(text.slice(hi, hi + 2))) hi += 1;
    while (hi < text.length && split(hi)) hi += 1;
    return { lo, hi, repl: text.slice(lo, c.lo) + c.repl + text.slice(c.hi, hi) };
  };
  /** @type {{raw: Change, wide: Change}[]} */ const out = [];
  for (let raw of list) {
    let wide = widen(raw);
    for (let last = out[out.length - 1]; last && wide.lo < last.wide.hi; last = out[out.length - 1]) {
      out.pop();
      raw = { lo: last.raw.lo, hi: raw.hi, repl: last.raw.repl + text.slice(last.raw.hi, raw.lo) + raw.repl };
      wide = widen(raw);
    }
    out.push({ raw, wide });
  }
  return out.map((x) => x.wide);
}

/**
 * The paragraph `para` (its XML, from <w:p to </w:p>) with `mark` on its paragraph mark: first in the w:rPr of its w:pPr.
 * @param {string} para
 * @param {string} mark
 */
function markParagraph(para, mark) {
  const { end: openEnd, empty } = /** @type {{end: number, empty: boolean}} */ (tags(para).next().value);
  const rPr = `<w:rPr>${mark}</w:rPr>`;
  if (empty) return `${para.slice(0, openEnd - 2)}><w:pPr>${rPr}</w:pPr></w:p>`;
  const put = (/** @type {number} */ from, /** @type {number} */ to, /** @type {string} */ what) => para.slice(0, from) + what + para.slice(to);
  let depth = 0;
  let inPPr = false;
  for (const t of tags(para, openEnd)) {
    if (!inPPr) {
      if (t.name !== 'w:pPr') break;
      if (t.empty) return put(t.start, t.end, `<w:pPr>${rPr}</w:pPr>`);
      inPPr = true;
    } else if (t.close) {
      if (!depth) return put(t.start, t.start, rPr);
      depth -= 1;
    } else {
      if (!depth && t.name === 'w:rPr') return t.empty ? put(t.start, t.end, rPr) : put(t.end, t.end, mark);
      if (!t.empty) depth += 1;
    }
  }
  return put(openEnd, openEnd, `<w:pPr>${rPr}</w:pPr>`);
}

/**
 * @typedef {object} Seg
 * @property {'t'|'fixed'} kind a <w:t> run text, or one tab / line break / non-breaking hyphen
 * @property {number} a start offset in the paragraph text
 * @property {number} b end offset in the paragraph text
 * @property {string} text
 * @property {number} tagStart xml offset of the element (<w:t, <w:tab, ...)
 * @property {number} end xml offset after the element (after </w:t>)
 * @property {number} [innerStart] xml offset of the text inside <w:t>
 * @property {number} [innerEnd]
 */
/**
 * @typedef {object} Para
 * @property {number} start xml offset of <w:p
 * @property {number} end xml offset after </w:p>
 * @property {number} closeStart xml offset of </w:p> (of a self-closed <w:p />: its end)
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
  // Deleted text (<w:del>) and text moved away (<w:moveFrom>) are not read, whatever they hold: a tab in them is no tab.
  // Stray and unclosed tags are ignored too.
  /** @type {number[]} */ const opened = [];
  /** @type {[number, number][]} */ const gone = []; // closed ones, outermost only, in order
  /** @type {number[]} */ const twins = []; // +1 where a twin's paragraphs start, -1 after they end
  const holdsParagraph = () => {
    const alt = alts[alts.length - 1];
    if (alt && !alt.seen) { alt.seen = true; alt.branches += 1; }
  };
  for (const t of tags(xml, 0, true)) {
    if (t.close && t.empty) continue; // `</w:p/>` is no tag
    const top = stack[stack.length - 1];
    const up = !top ? null : top.kind === 'p' ? top : top.up;
    if (up) { // a tag of paragraph `up`
      if (!up.begun) {
        up.begun = true;
        up.inPPr = !t.close && !t.empty && t.name === 'w:pPr'; // <w:pPr> comes first
      } else if (up.inPPr && t.close && t.name === 'w:pPr' && !up.children.length) {
        up.inPPr = false;
        up.own.length = 0; // its <w:tab> entries are tab stops, not text
      }
      if (t.name === 'w:t' ? !t.close && !t.empty : t.empty && FIXED_TAGS.has(t.name)) up.own.push(t);
    }
    if (t.name === 'mc:AlternateContent') {
      if (!t.close) {
        if (!t.empty) alts.push({ first: spans.length, branches: 0, seen: false });
        continue;
      }
      const alt = alts.pop();
      if (!alt?.branches) continue;
      holdsParagraph(); // the branch around it holds these paragraphs too
      if (alt.branches > 1) {
        twins[alt.first] = (twins[alt.first] ?? 0) + 1;
        twins[spans.length] = (twins[spans.length] ?? 0) - 1;
      }
    } else if (t.name === 'mc:Choice' || t.name === 'mc:Fallback') { // a new branch starts
      const alt = alts[alts.length - 1];
      if (alt && !t.close) alt.seen = false;
    } else if (t.name === 'w:del' || t.name === 'w:moveFrom') {
      if (!t.close) {
        if (!t.empty) opened.push(t.start); // self-closed: a paragraph mark's
        continue;
      }
      const at = opened.pop();
      if (at === undefined) continue;
      while (gone.length && gone[gone.length - 1][0] > at) gone.pop();
      gone.push([at, t.start]);
    } else if (t.name === 'w:p') {
      if (t.close) {
        const s = stack.pop();
        if (!s || s.kind !== 'p') throw new Error('unbalanced </w:p>');
        s.closeStart = t.start;
        s.end = t.end;
        if (s.up) s.up.children.push(s);
        continue;
      }
      const holder = top && top.kind !== 'p' ? top : null;
      const s = { kind: 'p', start: t.start, openEnd: t.end, closeStart: t.end, end: t.end, children: [], own: [], begun: false, inPPr: false, up, holder };
      holdsParagraph();
      spans.push(s);
      if (holder) holder.kids.push(s);
      if (!t.empty) stack.push(s); else if (up) up.children.push(s);
    } else if (t.name === 'w:tc') {
      if (!t.close) stack.push({ kind: 'tc', kids: [], up });
      else if (top?.kind === 'tc') stack.pop();
      else throw new Error('unbalanced </w:tc>');
    } else if (t.name === 'w:txbxContent') {
      if (!t.close) { if (!t.empty) stack.push({ kind: 'box', kids: [], up }); }
      else if (top?.kind === 'box') stack.pop();
      else throw new Error('unbalanced </w:txbxContent>');
    } else if (t.name === 'w:tbl') {
      if (!t.close && top && top.kind !== 'p') top.kids.push('tbl');
    }
  }
  if (stack.length) throw new Error('unclosed <w:p>, <w:tc> or <w:txbxContent>');
  const isGone = (/** @type {number} */ at) => { // binary search: the ranges are apart and in order
    let lo = 0;
    let hi = gone.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (gone[mid][1] < at) lo = mid + 1; else hi = mid;
    }
    return lo < gone.length && gone[lo][0] < at;
  };
  let inTwins = 0;
  return spans.map((p, i) => {
    inTwins += twins[i] ?? 0;
    /** @type {Seg[]} */ const segs = [];
    let pos = 0;
    let done = 0; // what lies before this is inside the text of a <w:t>
    let child = 0;
    for (const t of p.own) {
      if (t.start < done || isGone(t.start)) continue;
      const fixed = FIXED_TAGS.get(t.name);
      if (fixed) {
        segs.push({ kind: 'fixed', tagStart: t.start, end: t.end, a: pos, b: pos + 1, text: fixed });
        pos += 1;
        continue;
      }
      // the text must end before the paragraph does, or one inside it starts
      while (child < p.children.length && p.children[child].start < t.start) child += 1;
      END_T.lastIndex = t.end;
      const close = END_T.exec(xml);
      if (!close || close.index >= (p.children[child]?.start ?? p.closeStart)) throw new Error('unclosed <w:t>');
      done = END_T.lastIndex;
      const text = decode(xml.slice(t.end, close.index));
      segs.push({ kind: 't', tagStart: t.start, end: done, innerStart: t.end, innerEnd: close.index, a: pos, b: pos + text.length, text });
      pos += text.length;
    }
    // A cell or text box must end with a paragraph: its last one may go only if a paragraph sits right before it.
    const kids = p.holder ? p.holder.kids : [];
    const closing = kids[kids.length - 1] === p && (kids.length < 2 || kids[kids.length - 2] === 'tbl');
    return {
      start: p.start, end: p.end, openEnd: p.openEnd, closeStart: p.closeStart, leaf: p.children.length === 0,
      segs, text: segs.map((s) => s.text).join(''),
      mustStay: !closing ? null : p.holder.kind === 'tc' ? 'table cell' : 'text box', twin: inTwins > 0,
    };
  });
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
  if (NOT_XML.test(text)) {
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
const LETTER = /(?![\p{sc=Han}\p{sc=Hiragana}\p{sc=Katakana}\p{sc=Thai}])[\p{L}\p{M}\p{N}_]/u.source;
const WORD = new RegExp(`(?:${LETTER})+|[^]`, 'gu');
// the same characters, at the end of a string and at its start: between two of them there is no word boundary
const ENDS_IN_WORD = new RegExp(`(?:${LETTER})$`, 'u');
const STARTS_IN_WORD = new RegExp(`^(?:${LETTER})`, 'u');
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
 * With `by` (Track Changes is on, D44) the same changes are written as marks: the old words struck out, the new ones added.
 * @param {string} xml
 * @param {Para} p
 * @param {string} next
 * @param {{author: string, date: string}} [by]
 * @returns {string} the new document.xml
 */
export function replaceText(xml, p, next, by) {
  const { plain, marks, after, waits, nextId } = survey(xml, p);
  if (waits) throw new Error(WAITS);
  const mark = by && marker(by, nextId);
  if (!p.leaf) throw new Error('paragraph holds a text box: edit refused');
  if (typeof next !== 'string') throw new Error('new text must be a string');
  const old = p.text;
  if (old === next) return xml;
  if (!p.segs.length) {
    checkText(next);
    if (after) throw new Error(SPECIAL); // the new run would go at the end of the paragraph
    let run = `<w:r>${runText(next)}</w:r>`;
    if (mark) run = mark('ins', run);
    return p.end === p.openEnd
      ? `${xml.slice(0, p.start)}${xml.slice(p.start, p.openEnd - 2)}>${run}</w:p>${xml.slice(p.end)}`
      : `${xml.slice(0, p.closeStart)}${run}${xml.slice(p.closeStart)}`;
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
  /** @type {[number, number, [''|'ins'|'del', string][]][]} */ const swaps = []; // the same as marks, for markRuns
  /** @type {Map<Seg, Change[]>} */ const cuts = new Map(); // per <w:t>, offsets into its own text, left to right
  for (const { lo, hi, repl, into, around } of fitted) {
    if (into.kind === 'fixed') {
      const at = into.b === lo ? into.end : into.tagStart;
      if (mark) swaps.push([at, at, [['ins', runText(repl)]]]);
      else splices.push([at, at, runText(repl)]);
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
    const tag = xml.slice(tagStart, innerStart);
    const close = xml.slice(innerEnd, s.end);
    const written = (/** @type {string} */ open, /** @type {string} */ x) => `${/^\s|\s$/.test(decode(x)) ? keepSpaces(open) : open}${x}${close}`;
    if (mark) {
      /** @type {[''|'ins'|'del', string][]} */ const parts = [];
      let from = 0;
      for (const c of wholeWords(s.text, list)) {
        const [lo, hi] = [at(from), at(c.lo)];
        if (hi > lo) parts.push(['', written(tag, raw.slice(lo, hi))]);
        if (c.hi > c.lo) parts.push(['del', `<w:delText xml:space="preserve">${raw.slice(hi, at(c.hi))}</w:delText>`]);
        if (c.repl) parts.push(['ins', runText(c.repl)]);
        from = c.hi;
      }
      const rest = raw.slice(at(from));
      if (rest) parts.push(['', written(tag, rest)]);
      swaps.push([tagStart, s.end, parts]);
      continue;
    }
    const pieces = ['']; // the new content of this <w:t>, cut where a tab is written
    let from = 0;
    for (const c of list) {
      const [head, ...rest] = c.repl.split('\t').map(encode);
      pieces[pieces.length - 1] += raw.slice(from, at(c.lo)) + head;
      pieces.push(...rest);
      from = at(c.hi);
    }
    pieces[pieces.length - 1] += raw.slice(from);
    splices.push([tagStart, s.end, pieces.map((x, i) => {
      if (!x && pieces.length > 1) return ''; // no empty <w:t> beside a new tab
      return written(i ? '<w:t xml:space="preserve">' : tag, x);
    }).join('<w:tab/>')]);
  }
  if (mark) return markRuns(xml, p, swaps.sort((x, y) => x[0] - y[0] || x[1] - y[1]), mark);
  return splice(xml, splices.sort((x, y) => x[0] - y[0] || x[1] - y[1]));
}

/** Does the paragraph content `body` (from xml offset `from`) begin with a <w:pPr>? @param {string} body @param {number} [from] */
const startsWithPPr = (body, from) => tags(body, from).next().value?.name === 'w:pPr';

/**
 * The look of a paragraph: its own leading <w:pPr>, ended by depth, without its section break or a mark of ours. '' if it
 * has none, or if it never closes.
 * @param {string} body the paragraph after its opening tag
 */
function lookOf(body) {
  let out = '';
  let from = -1; // what is kept next starts here
  let depth = 0;
  let drop = 0; // depth of the element being left out; 0 outside one
  for (const t of tags(body)) {
    if (from < 0) {
      if (t.name !== 'w:pPr' || t.close || t.empty) return '';
      from = t.start;
    }
    if (!t.close && !drop && (t.name === 'w:sectPr' || t.name === 'w:ins' || t.name === 'w:del')) {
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

/**
 * The namespace and mc: attributes of the opening tag `tag`, as written: what a copy of the paragraph's look may need to be
 * read the same. Nothing else: an id such as w14:paraId must stay unique.
 * @param {string} tag
 */
function declarations(tag) {
  let out = '';
  ATTR.lastIndex = '<w:p'.length;
  for (let m = ATTR.exec(tag); m; m = ATTR.exec(tag)) if (/^(?:xmlns(?::|$)|mc:)/.test(m[1])) out += m[0];
  return out;
}

/**
 * A new paragraph holding `text`, with the look of `ref` (lookOf). `wrap` is given its run.
 * @param {string} xml @param {Para} ref @param {string} text @param {(run: string) => string} [wrap]
 */
function newParagraph(xml, ref, text, wrap = (run) => run) {
  checkText(text);
  const head = `<w:p${declarations(xml.slice(ref.start, ref.openEnd))}>`;
  return `${head}${lookOf(xml.slice(ref.openEnd, ref.end))}${wrap(`<w:r>${runText(text)}</w:r>`)}</w:p>`;
}

/**
 * A new paragraph next to `p`, with its look. With `by` (Track Changes is on) it is marked as added, words and paragraph mark.
 * After the last paragraph of the body it is the old last one's mark that is marked, as Word does for Enter at the end of a
 * document: the new paragraph's mark is then the document's own.
 * @param {string} xml @param {Para} p @param {string} text @param {'before'|'after'} side @param {{author: string, date: string}} [by]
 */
function insert(xml, p, text, side, by) {
  const found = survey(xml, p);
  if (found[side]) throw new Error('the new paragraph would land inside a field or a special content control: insert refused');
  const at = side === 'after' ? p.end : p.start;
  const around = (/** @type {string} */ added) => xml.slice(0, at) + added + xml.slice(at);
  if (!by) {
    if (found.joins[side]) throw new Error(JOINS);
    return around(newParagraph(xml, p, text));
  }
  const mark = marker(by, found.nextId);
  const added = newParagraph(xml, p, text, (run) => mark('ins', run));
  if (side === 'before' || found.next === 'w:p') return around(markParagraph(added, mark('ins')));
  const old = xml.slice(p.start, p.end);
  const last = found.body && (found.next === 'w:sectPr' || found.next === '/w:body');
  // the new paragraph's mark stays on Reject All, so it must carry the old one's whole look
  if (!last || found.marked || /<w:sectPr/.test(old) || (startsWithPPr(xml, p.openEnd) && !lookOf(xml.slice(p.openEnd, p.end)))) {
    throw new Error(`${IN_WORD} no paragraph that the new one can go in front of follows (a table, or the end of a cell or box, comes next): do it in Word`);
  }
  return `${xml.slice(0, p.start)}${markParagraph(old, mark('ins'))}${added}${xml.slice(p.end)}`;
}

/** @param {string} xml @param {Para} p @param {string} text @param {{author: string, date: string}} [by] */
export const insertAfter = (xml, p, text, by) => insert(xml, p, text, 'after', by);
/** @param {string} xml @param {Para} p @param {string} text @param {{author: string, date: string}} [by] */
export const insertBefore = (xml, p, text, by) => insert(xml, p, text, 'before', by);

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
  if (own.waits) throw new Error(WAITS);
  if (own.struckAbove) throw new Error(STRUCK_ABOVE);
  if (!own.body || !there.body) throw new Error(`move refused: the ${own.body ? 'anchor' : 'paragraph'} is not directly in the body of the document (it is in a table, text box, content control or the like): move it in Word`);
  const found = unmovable(xml, p);
  if (found) throw new Error(`move refused: the paragraph holds ${found}: move it in Word`);
  if (own.cut) throw new Error('move refused: the paragraph is part of a field that spans paragraphs: move it in Word');
  if (there[side]) throw new Error('move refused: the paragraph would land inside a field that spans paragraphs: move it in Word');
  const holds = holdsTable(xml, p);
  if (holds) throw new Error(`move refused: the paragraph ${holds}: move it in Word`);
  if (there.joins[side]) throw new Error(JOINS);
  const at = side === 'after' ? ref.end : ref.start;
  /** @type {[number, number, string]} */ const put = [at, at, xml.slice(p.start, p.end)];
  /** @type {[number, number, string]} */ const cut = [p.start, p.end, ''];
  return at <= p.start ? [put, cut] : [cut, put];
}

/** `run` with each <w:t> made a <w:delText>. @param {string} run */
const asDeleted = (run) => splice(run, [...tags(run)].filter((t) => t.name === 'w:t').map((t) => [
  t.start, t.end, t.close ? '</w:delText>' : `<w:delText xml:space="preserve"${t.empty ? '/' : ''}>`,
]));

/**
 * Remove `p`. With `by` (Track Changes is on) it stays in the file, struck out: every run inside <w:del>, its words in
 * <w:delText>, and the paragraph mark marked.
 * @param {string} xml @param {Para} p @param {{author: string, date: string}} [by]
 */
export function deleteParagraph(xml, p, by) {
  const found = survey(xml, p);
  if (found.waits) throw new Error(WAITS);
  if (found.cut) throw new Error('paragraph is part of a field or a special content control: delete refused');
  if (found.form) throw new Error('paragraph holds a form piece (a date picker, check box, drop-down, fill-in box or the like): delete refused, remove it in Word');
  if (/<w:sectPr/.test(xml.slice(p.start, p.end))) throw new Error('paragraph holds a section break: delete refused');
  if (p.mustStay) throw new Error(`last paragraph in a ${p.mustStay}: delete refused`);
  if (!by) {
    if (found.struckAbove) throw new Error(STRUCK_ABOVE);
    return xml.slice(0, p.start) + xml.slice(p.end);
  }
  if (found.next !== 'w:p') throw new Error(`${IN_WORD} no paragraph follows this one (a table, or the end of the document, a cell or a box, comes next): do it in Word`);
  // only what `move` carries is known to take a mark and keep its meaning
  const holds = unmovable(xml, p);
  if (holds) throw new Error(`${IN_WORD} the paragraph holds ${holds}, which bareoffice cannot strike out: do it in Word`);
  const mark = marker(by, found.nextId);
  const struck = runsOf(xml, p).sort((a, b) => a.start - b.start).map((r) => /** @type {[number, number, string]} */ ([
    r.start - p.start, r.end - p.start,
    mark('del', asDeleted(xml.slice(r.start, r.end))),
  ]));
  const para = markParagraph(splice(xml.slice(p.start, p.end), struck), mark('del'));
  return xml.slice(0, p.start) + para + xml.slice(p.end);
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
