// Step 7 go/no-go (D44): written as Word tracked changes, do Accept All and Reject All give back the asked and the old document?
//   node poc/m1/tracked.mjs make <folder>    before.docx, plain.docx, tracked.docx, edits.json
//   node poc/m1/tracked.mjs check <folder>   accepted.docx against plain.docx, rejected.docx against before.docx
// The marks are derived from the library's own result (old and new paragraph compared word by word, with their look), not
// from a second replace, so the plain and the tracked file say the same by design. A POC: it reads only the markup made here.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { readZip, entryData, replaceEntry } from '../../src/zip.js';
import { DOC_XML, paragraphs, replaceText, insertAfter, insertBefore, deleteParagraph } from '../../src/docx.js';
import { lcs } from '../../src/chunks.js';
import { T, makeZip } from '../../test/helpers.js';
import { docx, P, MIXED } from './cases.mjs';

const AUTHOR = 'agent:poc (bareoffice)';
const SETTINGS = 'word/settings.xml';

// What a Word save may change without changing words or look.
export const IGNORED = {
  'w:rsid* attributes': 'ids of editing sessions',
  'w:proofErr': 'where the spelling checker stopped',
  'w:lastRenderedPageBreak': 'where a page ended at the last layout',
  'w:lang': 'the language for proofing',
  'w:noProof': 'do not spell check',
  'run splitting': 'the look is compared character by character',
  'empty w:rPr / w:pPr': 'they set nothing',
  'order of attributes and of property elements': 'the schema fixes it, it carries nothing',
  'bookmark _GoBack': "Word's own mark of the last edit",
  "the paragraph mark's own w:rPr": 'the look of the pilcrow; printed as a note, never a failure',
};
const DROP = new Set(['w:proofErr', 'w:lastRenderedPageBreak', 'w:lang', 'w:noProof']);
// copied from src/docx.js (not exported)
export const REVISION = /^(?:w:(?:ins|del|moveFrom|moveTo|(?:moveFrom|moveTo)Range(?:Start|End)|(?:pPr|rPr|sectPr|tblPr|tblPrEx|tblGrid|trPr|tcPr)Change|numberingChange|cellIns|cellDel|cellMerge|customXml(?:Ins|Del|MoveFrom|MoveTo)Range(?:Start|End))|w14:(?:conflictIns|conflictDel|customXmlConflict(?:Ins|Del)Range(?:Start|End)))$/;

export const part = (buf, name = DOC_XML) => entryData(readZip(buf).entries.find((e) => e.name === name)).toString('utf8');
const encode = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const decode = (s) => s.replace(/&(#x[0-9a-fA-F]+|#\d+|\w+);/g, (m, e) => (e[0] !== '#' ? ENT[e] ?? m
  : String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : Number(e.slice(1)))));

// ---- the test document

const R = (rPr) => (rPr ? `<w:rPr>${rPr}</w:rPr>` : '');
const mixed = (pPr = '') => P(pPr, ...MIXED.map(([t, look]) => T(t, R(look))));
const plainP = (text) => P(T(text));
const tabbed = (...cells) => cells.map((c) => (c ? T(c) : '')).join('<w:r><w:tab/></w:r>');
const CENTRE = '<w:pPr><w:jc w:val="center"/></w:pPr>';
const SECT = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

const between = (n) => plainP(`Untouched line ${n} stays exactly as it was.`);
// each entry: a paragraph; an untouched one goes before every entry but the first. Made when asked: cases.mjs imports this file back
const LINES = () => [
  plainP('This first line of the document will be deleted.'),
  mixed(), // (a)
  P(...[['Second list: ', ''], ['early ', '<w:b/>'], ['orders close on Friday ', '<w:i/>'], ['at noon, and late ', '<w:color w:val="1F4E79"/>'],
    ['orders wait ', '<w:sz w:val="28"/>'], ['until Monday.', '<w:u w:val="single"/>']].map(([t, l]) => T(t, R(l)))), // (b)
  P(T('Members pay '), T('half the usual ', R('<w:b/><w:color w:val="C00000"/>')), T('price on plants ', R('<w:i/>')), T('this month.')), // (c)
  P(tabbed('Name:', '')), // (d)
  P(tabbed('Reference', '4471')),
  plainP('We will send the parcel.'), // (e) add at the end
  plainP('Please do not ever park in the front yard after dark.'), // (e) remove
  plainP('Anchor: a paragraph goes after this one.'), // (f)
  plainP('Anchor: a paragraph goes before this one.'),
  plainP('Anchor: two paragraphs go after this one.'),
  mixed('<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'), // (g)
  P(CENTRE, tabbed('Centred total', '18'), T(' pounds', R('<w:b/>'))),
  [plainP('Here a new line goes in, then the next one goes out.'), P(T('Deleted right after an insert.', R('<w:i/>'))), ''].join(''), // (h)
  [plainP('Deleted right before an insert.'), plainP('This one follows the deleted line.')].join(''),
  P(T('Fish & chips < 5 > 3 pounds 😀  with  double  spaces.'.replace(/&/g, '&amp;').replace('< 5 >', '&lt; 5 &gt;'))), // (j)
  P(CENTRE, T('The last paragraph of the document.', R('<w:b/>'))), // (i)
];

const replace = (at, from, to) => ({ op: 'replace', at, from, to });
const EDITS = [
  { op: 'delete', at: 'This first line' },
  replace('Our spring catalogue', 'garden', 'kitchen'),
  replace('Second list', 'early', 'all'),
  replace('Second list', 'Monday', 'the following Tuesday'),
  replace('Members pay', 'usual price', 'normal cost'),
  replace('Name:', 'Name:\t', 'Name:\tSam Sample'),
  replace('Reference\t', 'Reference', 'Order'),
  replace('We will send', 'parcel.', 'parcel. It leaves on Monday.'),
  replace('Please do not', 'not ever park', 'not park'),
  { op: 'insertAfter', at: 'Anchor: a paragraph goes after', text: 'A new line added after the anchor.' },
  { op: 'insertBefore', at: 'Anchor: a paragraph goes before', text: 'Added before:\twith a tab in it.' },
  { op: 'insertAfter', at: 'Anchor: two paragraphs', text: 'First of two new lines.' },
  { op: 'insertAfter', at: 'First of two new', text: 'Second of two new lines.' },
  { op: 'delete', at: 'Our spring catalogue', nth: 1 },
  { op: 'delete', at: 'Centred total' },
  { op: 'insertAfter', at: 'Here a new line goes in', text: 'Inserted, and the line after me is deleted.' },
  { op: 'delete', at: 'Deleted right after' },
  { op: 'delete', at: 'Deleted right before' },
  { op: 'insertBefore', at: 'This one follows', text: 'Inserted, and the line before me was deleted.' },
  replace('Fish & chips', 'chips < 5 > 3 pounds 😀', 'peas & mash <2> 🎉  now'),
  { op: 'insertAfter', at: 'The last paragraph', text: 'A new line after the very last one.' },
];

function makeBefore() {
  const body = LINES().map((p, i) => (i ? between(i) : '') + p).join('');
  return docx(body + SECT);
}

/**
 * The edits made by the library, and beside them one entry per paragraph of the marked file:
 * {old: its XML before, or null if inserted; gone: deleted}.
 */
function apply(before) {
  let xml = part(before);
  const list = paragraphs(xml).map((p) => ({ old: xml.slice(p.start, p.end), gone: false }));
  for (const e of EDITS) {
    const paras = paragraphs(xml);
    const found = paras.flatMap((p, i) => (p.text.startsWith(e.at) ? [i] : []));
    const i = found[e.nth ?? 0];
    assert.ok(i !== undefined, `no paragraph starts with ${e.at}`);
    const p = paras[i];
    const k = list.flatMap((x, j) => (x.gone ? [] : [j]))[i]; // its place in the list, deleted ones counted
    if (e.op === 'replace') {
      assert.ok(p.text.includes(e.from), `${e.at}: no "${e.from}"`);
      xml = replaceText(xml, p, p.text.replace(e.from, () => e.to));
    } else if (e.op === 'delete') {
      xml = deleteParagraph(xml, p);
      list[k].gone = true;
    } else {
      const after = e.op === 'insertAfter';
      xml = (after ? insertAfter : insertBefore)(xml, p, e.text);
      list.splice(after ? k + 1 : k, 0, { old: null, gone: false });
    }
  }
  return { xml, list };
}

// ---- the marks

/** A paragraph made of runs of text and tabs, as its pPr and one atom per character: {ch, rPr}. Anything else throws. */
function atoms(p) {
  const m = /^<w:p>(<w:pPr>.*?<\/w:pPr>)?(.*)<\/w:p>$/s.exec(p);
  assert.ok(m, `not a simple paragraph: ${p}`);
  const out = [];
  const rest = m[2].replace(/<w:r>(<w:rPr>.*?<\/w:rPr>)?((?:<w:t(?: [^>]*)?>[^<]*<\/w:t>|<w:tab\/>)*)<\/w:r>/gs, (_, rPr = '', content) => {
    for (const c of content.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:tab\/>/g)) {
      for (const ch of c[1] === undefined ? ['\t'] : decode(c[1])) out.push({ ch, rPr });
    }
    return '';
  });
  assert.equal(rest, '', `not read: ${rest}`);
  return { pPr: m[1] ?? '', atoms: out };
}

/** Atoms as words (one token per space, mark or tab, as in src/docx.js). Two are the same if words and looks are. */
function words(list) {
  let at = 0;
  return (list.map((a) => a.ch).join('').match(/[\p{L}\p{M}\p{N}_]+|[^]/gu) ?? []).map((w) => {
    const part_ = list.slice(at, at += [...w].length);
    return { atoms: part_, key: JSON.stringify(part_.map((a) => [a.ch, a.rPr])), solid: /\S/.test(w) };
  });
}

/** Atoms as runs, one for each stretch of the same look. `deleted`: w:delText instead of w:t. */
function runs(list, deleted = false) {
  const tag = deleted ? 'w:delText' : 'w:t';
  const out = [];
  for (let i = 0; i < list.length;) {
    let j = i;
    while (j < list.length && list[j].rPr === list[i].rPr) j += 1;
    const content = list.slice(i, j).map((a) => a.ch).join('').split(/(\t)/)
      .map((x) => (x === '\t' ? '<w:tab/>' : x && `<${tag} xml:space="preserve">${encode(x)}</${tag}>`)).join('');
    out.push(`<w:r>${list[i].rPr}${content}</w:r>`);
    i = j;
  }
  return out.join('');
}

function marker() {
  let id = 100;
  const date = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  const attrs = () => `w:id="${id++}" w:author="${AUTHOR}" w:date="${date}"`;
  const wrap = (name, list) => (list.length ? `<w:${name} ${attrs()}>${runs(list, name === 'del')}</w:${name}>` : '');
  /** `pPr` with the paragraph mark marked. In w:pPr, w:rPr comes last but for sectPr and pPrChange (none here); ins/del lead it. */
  const markPara = (pPr, name) => {
    const mark = `<w:${name} ${attrs()}/>`;
    if (!pPr) return `<w:pPr><w:rPr>${mark}</w:rPr></w:pPr>`;
    return pPr.includes('<w:rPr>') ? pPr.replace('<w:rPr>', () => `<w:rPr>${mark}`) : pPr.replace('</w:pPr>', () => `<w:rPr>${mark}</w:rPr></w:pPr>`);
  };
  return {
    whole(p, name) {
      const { pPr, atoms: list } = atoms(p);
      return `<w:p>${markPara(pPr, name)}${wrap(name, list)}</w:p>`;
    },
    changed(old, next) {
      const a = atoms(old);
      const b = atoms(next);
      assert.equal(b.pPr, a.pPr);
      const wa = words(a.atoms);
      const wb = words(b.atoms);
      const same = lcs(wa.map((w) => w.key), wb.map((w) => w.key), wa.map((w) => (w.solid ? 1000 : 1))); // a kept word outweighs any spaces
      let i = 0;
      let j = 0;
      let out = '';
      let keep = [];
      for (const [mi, mj] of [...same, [wa.length, wb.length]]) {
        const del = wa.slice(i, mi).flatMap((w) => w.atoms);
        const ins = wb.slice(j, mj).flatMap((w) => w.atoms);
        if (del.length || ins.length) { out += runs(keep) + wrap('del', del) + wrap('ins', ins); keep = []; }
        if (mi < wa.length) keep.push(...wa[mi].atoms);
        i = mi + 1;
        j = mj + 1;
      }
      return `<w:p>${a.pPr}${out}${runs(keep)}</w:p>`;
    },
    /** An unmarked paragraph whose mark alone is new: see `tracked`. */
    newMark(p) {
      const { pPr } = atoms(p);
      return `<w:p>${markPara(pPr, 'ins')}${p.slice('<w:p>'.length + pPr.length)}`;
    },
  };
}

/** The marked document.xml, from the old paragraphs and the library's result. */
function tracked(oldXml, { xml, list }) {
  const old = paragraphs(oldXml);
  const start = old[0].start;
  const end = old[old.length - 1].end;
  assert.equal(old.map((p) => oldXml.slice(p.start, p.end)).join(''), oldXml.slice(start, end), 'something stands between the paragraphs');
  const now = paragraphs(xml).map((p) => xml.slice(p.start, p.end));
  const mark = marker();
  let n = 0;
  const all = list.map((x) => ({ ...x, now: x.gone ? null : now[n++] }));
  // New paragraphs at the very end of the body. Rejecting an inserted paragraph mark joins what is left into the NEXT
  // paragraph, and the last one has none. So as Word does for Enter at the end of the document: the new marks are the old
  // last paragraph's and every new one's but the last, whose mark is the document's own final mark.
  let tail = all.length;
  while (tail && all[tail - 1].old === null) tail -= 1;
  if (tail < all.length) {
    const last = all[tail - 1];
    assert.ok(!last.gone && last.old === last.now, 'the last old paragraph was changed too: not handled');
    for (const x of all.slice(tail)) assert.equal(atoms(x.now).pPr, atoms(last.old).pPr, 'a new last paragraph with another look: not handled');
  }
  const body = all.map((x, i) => {
    if (x.gone) return mark.whole(x.old, 'del');
    let p;
    if (x.old === null) p = mark.whole(x.now, 'ins');
    else p = x.old === x.now ? x.old : mark.changed(x.old, x.now);
    if (tail === all.length || i < tail - 1) return p;
    if (i === tail - 1) return mark.newMark(p);
    return i === all.length - 1 ? p.replace(/<w:rPr><w:ins [^>]*\/><\/w:rPr>/, '').replace('<w:pPr></w:pPr>', '') : p;
  }).join('');
  return { xml: oldXml.slice(0, start) + body + oldXml.slice(end), all };
}

// Every element of CT_Settings that comes before w:trackRevisions (ECMA-376 17.15.1.78).
const BEFORE_TRACK = ['writeProtection', 'view', 'zoom', 'removePersonalInformation', 'removeDateAndTime', 'doNotDisplayPageBoundaries',
  'displayBackgroundShape', 'printPostScriptOverText', 'printFractionalCharacterWidth', 'printFormsData', 'embedTrueTypeFonts', 'embedSystemFonts',
  'saveSubsetFonts', 'saveFormsData', 'mirrorMargins', 'alignBordersAndEdges', 'bordersDoNotSurroundHeader', 'bordersDoNotSurroundFooter',
  'gutterAtTop', 'hideSpellingErrors', 'hideGrammaticalErrors', 'activeWritingStyle', 'proofState', 'formsDesign', 'attachedTemplate',
  'linkStyles', 'stylePaneFormatFilter', 'stylePaneSortMethod', 'documentType', 'mailMerge', 'revisionView'];

/** The package with `documentXml` and Track Changes switched on. */
export function switchedOn(buf, documentXml) {
  const out = replaceEntry(readZip(buf), DOC_XML, Buffer.from(documentXml, 'utf8'));
  const zip = readZip(out);
  const settings = zip.entries.find((e) => e.name === SETTINGS);
  if (settings) {
    const xml = entryData(settings).toString('utf8');
    assert.ok(!xml.includes('<w:trackRevisions'), 'the base already has the switch');
    let at = xml.indexOf('>', xml.indexOf('<w:settings')) + 1;
    for (const name of BEFORE_TRACK) {
      for (const m of xml.matchAll(new RegExp(`<w:${name}(?=[\\s/>])(?:[^>]*/>|[\\s\\S]*?</w:${name}>)`, 'g'))) at = Math.max(at, m.index + m[0].length);
    }
    return replaceEntry(zip, SETTINGS, Buffer.from(`${xml.slice(0, at)}<w:trackRevisions/>${xml.slice(at)}`, 'utf8'));
  }
  const add = (xml, tag, end) => xml.replace(end, () => `${tag}${end}`);
  const entries = zip.entries.map((e) => {
    let data = entryData(e);
    if (e.name === '[Content_Types].xml') {
      data = Buffer.from(add(data.toString('utf8'), `<Override PartName="/${SETTINGS}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>`, '</Types>'));
    } else if (e.name === 'word/_rels/document.xml.rels') {
      data = Buffer.from(add(data.toString('utf8'), '<Relationship Id="rIdTrackedSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>', '</Relationships>'));
    }
    return { name: e.name, data };
  });
  entries.push({ name: SETTINGS, data: Buffer.from('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:trackRevisions/></w:settings>') });
  return makeZip(entries);
}

export function make(folder) {
  const before = makeBefore();
  const done = apply(before);
  const plain = replaceEntry(readZip(before), DOC_XML, Buffer.from(done.xml, 'utf8'));
  const marked = tracked(part(before), done);
  const both = switchedOn(before, marked.xml);
  // what the library reads in the marked file: the plain texts, and nothing where a paragraph is struck out
  const read = paragraphs(marked.xml).map((p) => p.text);
  assert.equal(read.length, marked.all.length);
  const notes = [];
  marked.all.forEach((x, i) => {
    if (!x.gone) return assert.equal(read[i], paragraphs(x.now)[0].text, `paragraph ${i + 1}`);
    // known gap in src/docx.js: it skips w:delText but still reads a w:tab inside w:del. Nothing else may be read.
    const left = paragraphs(x.old)[0].text.replace(/[^\t\n]/g, '');
    assert.equal(read[i], left, `paragraph ${i + 1}, deleted`);
    if (left) notes.push(`NOTE paragraph ${i + 1} is deleted but paragraphs() reads ${JSON.stringify(left)}, not "": src/docx.js counts a deleted tab`);
  });
  const files = { 'before.docx': before, 'plain.docx': plain, 'tracked.docx': both, 'edits.json': `${JSON.stringify(EDITS, null, 2)}\n` };
  fs.mkdirSync(folder, { recursive: true });
  for (const name of Object.keys(files)) if (fs.existsSync(path.join(folder, name))) throw new Error(`${path.join(folder, name)} exists: not overwritten`);
  for (const [name, data] of Object.entries(files)) fs.writeFileSync(path.join(folder, name), data, { flag: 'wx' });
  return notes;
}

// ---- the check

/** document.xml as a tree of {name, attrs, kids, text}. */
function tree(xml) {
  const root = { name: '', attrs: {}, kids: [], text: '' };
  const open = [root];
  for (const m of xml.matchAll(/<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<(\/?)([^\s/>!?]+)((?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g)) {
    const [, close, name, attrs, empty, text] = m;
    if (text !== undefined) open[open.length - 1].text += decode(text);
    else if (close) open.pop();
    else if (name) {
      const node = { name, attrs: {}, kids: [], text: '' };
      for (const a of attrs.matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) node.attrs[a[1]] = decode(a[2] ?? a[3]);
      open[open.length - 1].kids.push(node);
      if (!empty) open.push(node);
    }
  }
  return root;
}
const all = (node) => [node, ...node.kids.flatMap(all)];

/** One element as a string that does not depend on what IGNORED names. '' for an ignored or empty property element. */
function canon(n) {
  if (DROP.has(n.name)) return '';
  const attrs = Object.entries(n.attrs).filter(([k]) => !/^w:rsid/.test(k)).map(([k, v]) => `${k}=${v}`).sort();
  const kids = n.kids.map(canon).filter(Boolean).sort();
  if (!attrs.length && !kids.length && (n.name === 'w:rPr' || n.name === 'w:pPr')) return '';
  return `<${[n.name, ...attrs].join(' ')}${kids.length ? ` ${kids.join('')}` : ''}>`;
}

/** Every paragraph: {pPr, mark (the look of its paragraph mark), chars: [{ch, look}]}. What is not text is a "character" too. */
function read(root) {
  const goBack = new Set(all(root).filter((n) => n.name === 'w:bookmarkStart' && n.attrs['w:name'] === '_GoBack').map((n) => n.attrs['w:id']));
  return all(root).filter((n) => n.name === 'w:p').map((p) => {
    const pPr = p.kids.find((k) => k.name === 'w:pPr');
    const rPr = pPr?.kids.find((k) => k.name === 'w:rPr');
    const chars = [];
    const other = (n, look) => chars.push({ ch: canon(n), look });
    const walk = (n, look) => {
      if (n === pPr || DROP.has(n.name) || n.name === 'w:rPr') return;
      if ((n.name === 'w:bookmarkStart' || n.name === 'w:bookmarkEnd') && goBack.has(n.attrs['w:id'])) return;
      if (n.name === 'w:r') {
        const own = n.kids.find((k) => k.name === 'w:rPr');
        for (const k of n.kids) walk(k, own ? canon(own) : '');
      } else if (n.name === 'w:t' || n.name === 'w:delText') {
        for (const ch of n.text) chars.push({ ch, look });
      } else if (n.name === 'w:tab') chars.push({ ch: '\t', look });
      else if ((n.name === 'w:br' || n.name === 'w:cr') && !Object.keys(n.attrs).length) chars.push({ ch: '\n', look });
      else if (n.name === 'w:noBreakHyphen') chars.push({ ch: '‑', look });
      else if (n.name === 'w:hyperlink' || n.name === 'w:ins' || n.name === 'w:del') { // marks are reported on their own
        for (const k of n.kids) walk(k, look);
      } else other(n, look);
    };
    for (const k of p.kids) walk(k, '');
    const props = pPr ? canon({ ...pPr, kids: pPr.kids.filter((k) => k !== rPr) }) : '';
    return { pPr: props, mark: rPr ? canon(rPr) : '', chars };
  });
}

const textOf = (p) => p.chars.map((c) => c.ch).join('');
const q = JSON.stringify;

/** Differences between a saved file and what it must equal, one line each. */
function compare(got, want, name, wantName) {
  const out = [];
  const notes = [];
  if (got.length !== want.length) out.push(`${name}: ${got.length} paragraphs, ${wantName} has ${want.length}`);
  // pair equal texts first, so one extra or missing paragraph does not shift all the ones after it
  const pairs = [];
  let i = 0;
  let j = 0;
  for (const [mi, mj] of [...lcs(got.map((p) => q(textOf(p))), want.map((p) => q(textOf(p)))), [got.length, want.length]]) {
    while (i < mi && j < mj) pairs.push([i++, j++]);
    while (i < mi) out.push(`${name} paragraph ${i + 1}: extra ${q(textOf(got[i++]))}, ${wantName} has none`);
    while (j < mj) out.push(`${name}: missing ${wantName} paragraph ${j + 1} ${q(textOf(want[j++]))}`);
    if (mi < got.length) pairs.push([mi, mj]);
    i = mi + 1;
    j = mj + 1;
  }
  for (const [a, b] of pairs) {
    const g = got[a];
    const w = want[b];
    const at = `${name} paragraph ${a + 1}`;
    if (g.pPr !== w.pPr) out.push(`${at}: paragraph properties ${q(g.pPr)}, ${wantName} ${q(w.pPr)}`);
    if (g.mark !== w.mark) notes.push(`note ${at}: paragraph mark look ${q(g.mark)}, ${wantName} ${q(w.mark)}`);
    if (textOf(g) !== textOf(w)) { out.push(`${at}: text ${q(textOf(g))}, ${wantName} ${q(textOf(w))}`); continue; }
    for (let k = 0; k < g.chars.length;) {
      let end = k + 1;
      const x = g.chars[k].look;
      const y = w.chars[k].look;
      while (end < g.chars.length && g.chars[end].look === x && w.chars[end].look === y) end += 1;
      if (x !== y) out.push(`${at}: look of ${q(g.chars.slice(k, end).map((c) => c.ch).join(''))} is ${q(x)}, ${wantName} ${q(y)}`);
      k = end;
    }
  }
  return { out, notes };
}

/** {ok, lines} for accepted.docx and rejected.docx in `folder`. */
export function check(folder) {
  const load = (name) => part(fs.readFileSync(path.join(folder, name)));
  const marked = load('tracked.docx');
  const lines = [];
  let ok = true;
  for (const [name, wantName] of [['accepted.docx', 'plain.docx'], ['rejected.docx', 'before.docx']]) {
    if (!fs.existsSync(path.join(folder, name))) { lines.push(`${name}: not there`, `FAIL ${name}`); ok = false; continue; }
    const xml = load(name);
    const root = tree(xml);
    const { out, notes } = compare(read(root), read(tree(load(wantName))), name, wantName);
    if (xml === marked) out.push(`${name}: the same document.xml as tracked.docx: nothing was accepted or rejected`);
    const left = all(root).filter((n) => REVISION.test(n.name)).map((n) => n.name);
    if (left.length) out.push(`${name}: ${left.length} revision marks left: ${[...new Set(left)].join(', ')}`);
    lines.push(...out, ...notes, `${out.length ? 'FAIL' : 'PASS'} ${name}`);
    ok &&= !out.length;
  }
  return { ok, lines };
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const [cmd, folder] = process.argv.slice(2);
  if (cmd === 'make' && folder) {
    for (const note of make(folder)) console.log(note);
    console.log(`made before.docx, plain.docx, tracked.docx, edits.json in ${folder}`);
  } else if (cmd === 'check' && folder) {
    const { ok, lines } = check(folder);
    console.log(lines.join('\n'));
    process.exitCode = ok ? 0 : 1;
  } else {
    console.error('usage: node poc/m1/tracked.mjs make|check <folder>');
    process.exitCode = 2;
  }
}
