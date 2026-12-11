// borrowed-from: fwdloop src/docx.js@1ef038e1 (paragraph + <w:t> text scan, entity decoding).
// Adapted: paragraphs are found with a depth scan (a text box can nest a paragraph inside a paragraph),
// <w:pPr> is masked out (its <w:tab> entries are tab STOPS, not tab characters), and paragraphs can be
// edited IN PLACE: only the <w:t> contents that hold changed characters are rewritten.

const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const decode = (s) => s.replace(/&(amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);/g, (_, e) => (
  e[0] === '#' ? String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)) : ENT[e]));
const encode = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

const P_TAG = /<w:p(?=[\s>/])[^>]*?(\/?)>|<\/w:p>/g;
// `<w:t(?:\s[^>]*[^>/])?>` does not match a self-closed `<w:t />` (it would swallow text up to the next </w:t>).
const SEG = /<w:t(?:\s[^>]*[^>/])?>([\s\S]*?)<\/w:t>|<w:tab(?=[\s/])[^>]*\/>|<w:(?:br|cr)(?=[\s/])[^>]*\/>/g;

/** Every paragraph in document.xml, in order: { start, end, openEnd, leaf, segs, text }. */
export function paragraphs(xml) {
  const spans = [];
  const stack = [];
  P_TAG.lastIndex = 0;
  for (let m = P_TAG.exec(xml); m; m = P_TAG.exec(xml)) {
    if (m[0] === '</w:p>') {
      const s = stack.pop();
      if (!s) throw new Error('unbalanced </w:p>');
      s.end = m.index + m[0].length;
      if (stack.length) stack[stack.length - 1].children.push(s);
    } else {
      const s = { start: m.index, openEnd: m.index + m[0].length, end: -1, children: [] };
      spans.push(s);
      if (m[1] === '/') { s.end = s.openEnd; if (stack.length) stack[stack.length - 1].children.push(s); } else stack.push(s);
    }
  }
  if (stack.length) throw new Error('unclosed <w:p>');
  for (const p of spans) {
    const masked = p.children.map((c) => [c.start, c.end]);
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
    p.text = p.segs.map((s) => s.text).join('');
    delete p.children;
  }
  return spans;
}

/**
 * Replace a paragraph's text in place. Only the changed middle (old text minus the common prefix and suffix)
 * moves: it lands in the run where the change starts, so unchanged characters keep their run (and formatting).
 * @returns {string} the new document.xml
 */
export function replaceText(xml, p, next) {
  if (!p.leaf) throw new Error('paragraph holds a text box: edit refused');
  const old = p.text;
  if (old === next) return xml;
  let pre = 0;
  while (pre < old.length && pre < next.length && old[pre] === next[pre]) pre += 1;
  let suf = 0;
  while (suf < old.length - pre && suf < next.length - pre && old[old.length - 1 - suf] === next[next.length - 1 - suf]) suf += 1;
  const lo = pre; const hi = old.length - suf;
  const repl = next.slice(pre, next.length - suf);
  if (/[\t\n]/.test(repl)) throw new Error('new text adds a tab or line break: not in v1');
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
    const keepL = old.slice(s.a, Math.max(s.a, Math.min(s.b, lo)));
    const keepR = old.slice(Math.min(s.b, Math.max(s.a, hi)), s.b);
    const text = keepL + (s === anchor ? repl : '') + keepR;
    out = out.slice(0, s.innerStart) + encode(text) + out.slice(s.innerEnd);
    const tag = out.slice(s.tagStart, s.innerStart);
    if (/^\s|\s$/.test(text) && !/xml:space="preserve"/.test(tag)) {
      out = `${out.slice(0, s.tagStart)}${tag.replace(/^<w:t/, '<w:t xml:space="preserve"')}${out.slice(s.innerStart)}`;
    }
  }
  return out;
}

/** A new paragraph that copies `ref`'s paragraph properties (minus any section break), holding `text`. */
function newParagraph(xml, ref, text) {
  if (/[\t\n]/.test(text)) throw new Error('tabs and line breaks: not in v1');
  const pPr = /^\s*(<w:pPr>[\s\S]*?<\/w:pPr>)/.exec(xml.slice(ref.openEnd, ref.end));
  const props = pPr ? pPr[1].replace(/<w:sectPr[\s\S]*?<\/w:sectPr>/, '') : '';
  return `<w:p>${props}<w:r><w:t xml:space="preserve">${encode(text)}</w:t></w:r></w:p>`;
}

export const insertAfter = (xml, p, text) => xml.slice(0, p.end) + newParagraph(xml, p, text) + xml.slice(p.end);
export const insertBefore = (xml, p, text) => xml.slice(0, p.start) + newParagraph(xml, p, text) + xml.slice(p.start);

export function deleteParagraph(xml, p) {
  const body = xml.slice(p.start, p.end);
  if (/<w:sectPr/.test(body)) throw new Error('paragraph holds a section break: delete refused');
  if (/<w:tc>\s*(<w:tcPr>[\s\S]*?<\/w:tcPr>\s*)?$/.test(xml.slice(Math.max(0, p.start - 2000), p.start)) && /^\s*<\/w:tc>/.test(xml.slice(p.end))) {
    throw new Error('last paragraph in a table cell: delete refused');
  }
  return xml.slice(0, p.start) + xml.slice(p.end);
}
