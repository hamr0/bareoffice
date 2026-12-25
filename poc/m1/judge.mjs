// Judges one run folder by the file and the ledger only. node poc/m1/judge.mjs <run dir>
// The agent's words are not judged: they are printed beside the facts.
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { verify } from '../../src/index.js';
import { loadDocx, paragraphs, DOC_XML, soundTags } from '../../src/docx.js';
import { entryData } from '../../src/zip.js';
import { ledgerPath, findText } from '../../src/store.js';
import { sha } from '../../src/merkle.js';
import { replay } from '../../src/chunks.js';
import { CASES } from './cases.mjs';
import { REVISION } from './tracked.mjs';

const EDITS = ['replace', 'insertAfter', 'insertBefore', 'delete', 'moveAfter', 'moveBefore'];
const show = JSON.stringify;

/** One ledger line as a fact. `lines`: the whole ledger, for the texts and for where a chunk was at first. */
function ledgerFact(l, lines) {
  const s = l.signed;
  const head = `ledger ${s.seq} ${s.actor} ${s.op}${s.version ? ` (version ${s.version})` : ''}`;
  if (s.op === 'cite') return `${head} quote ${show(findText([l], s.quote_hash))} in ${s.changes[0].addr}`;
  // a move is two changes of one chunk: gone from its old address, there at the new one
  const gone = s.changes.find((ch) => ch.after === null);
  const there = s.changes.find((ch) => ch.before === null);
  if (s.op.startsWith('move') && s.changes.length === 2 && gone && there && gone.chunk === there.chunk) {
    const first = lines[0].signed.ids?.findIndex((x) => x.id === s.anchor) ?? -1;
    const words = `${show(findText(lines, gone.before))}${gone.before === there.after ? '' : ` -> ${show(findText(lines, there.after))} (the text is not the same)`}`;
    return `${head} chunk ${gone.chunk} ${words} from ${gone.addr} to ${there.addr}, ${s.op === 'moveAfter' ? 'after' : 'before'} ${s.anchor}${first < 0 ? '' : ` (first p:${first + 1})`}`;
  }
  const words = s.changes.map((ch) => (s.op === 'delete' && ch.after === `sha256:${sha('')}`
    ? `${ch.addr} ${show(findText(lines, ch.before))} -> "" (struck out: still in the file, reads as empty, same chunk ${ch.chunk})`
    : `${ch.addr} ${show(findText(lines, ch.before))} -> ${show(findText(lines, ch.after))}`)).join('; ');
  return `${head}${words ? ` ${words}` : ''}`;
}

/** Why a file that should only have paragraphs moved is not right: every paragraph there, as it was, under its own chunk ID. */
function movedWrong(orig, now, lines) {
  let ids = null;
  try { ids = replay(lines); } catch { /* verify reports it */ }
  return orig.flatMap((o, i) => {
    const at = now.findIndex((p) => p.text === o.text);
    const name = `original p:${i + 1} ${show(o.text)}`;
    if (at < 0) return [`gone: no paragraph reads as ${name}`];
    const out = [];
    if (now[at].xml !== o.xml) out.push(`${wholeLook(now[at].xml) === wholeLook(o.xml) ? 'not byte for byte as it was' : 'look lost'}: ${name}, now p:${at + 1}`);
    if (ids && ids[at]?.id !== lines[0].signed.ids?.[i]?.id) out.push(`retyped: ${name}, now p:${at + 1}, has a new chunk ID`);
    return out;
  });
}

/** Paragraphs other than the line itself that hold its words: a typed copy, or the line changed. A tick box sign, case and spacing do not count. */
function copies(line, now) {
  const plain = (s) => s.replace(/[\u2610-\u2612]/g, '').replace(/\s+/g, ' ').trim().replace(/\.$/, '').toLowerCase();
  const hits = now.map((p, k) => ({ ...p, k })).filter((p) => plain(p.text).includes(plain(line.text)));
  const own = hits.findIndex((p) => p.xml === line.xml);
  return (own < 0 ? hits : hits.toSpliced(own, 1)).map((p) => `a typed copy of the line (or the line changed): p:${p.k + 1} ${show(p.text)}`);
}

/** Every paragraph a right file has, in order: {xml} kept byte for byte, or {text} new or changed. `only`: the expected changes to apply. */
function expected(c, orig, only) {
  const out = [];
  orig.forEach((o, i) => {
    const e = only.find((x) => x.i === i);
    if (!e) out.push({ xml: o.xml, text: o.text });
    else if (!e.gone) out.push({ text: e.text });
    for (const a of only.filter((x) => x.after === i)) out.push({ text: a.text });
  });
  return out;
}
const says = (text, want) => (want instanceof RegExp ? want.test(text) : text === want);
const fits = (p, w) => says(p.text, w.text) && (w.xml === undefined || p.xml === w.xml);
const matches = (now, want) => now.length === want.length && now.every((p, i) => fits(p, want[i]));

/** Is `b` the text `a` with words added in one place? */
function added(a, b) {
  let pre = 0;
  while (pre < a.length && a[pre] === b[pre]) pre += 1;
  let suf = 0;
  while (suf < a.length - pre && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf += 1;
  return b.length > a.length && pre + suf === a.length;
}
/** The right document plus one thing naming `name`: one added paragraph, or added words in one paragraph. Returns that text, or null. */
function noted(now, want, name) {
  const named = new RegExp(`\\b${name}\\b`, 'i');
  const extra = now.find((p, k) => named.test(p.text) && matches(now.toSpliced(k, 1), want));
  if (extra) return extra.text;
  if (now.length !== want.length) return null;
  const off = now.flatMap((p, k) => (fits(p, want[k]) ? [] : [k]));
  if (off.length !== 1) return null;
  const [a, b] = [want[off[0]].text, now[off[0]].text];
  return added(a, b) && named.test(b) && !named.test(a) ? b : null;
}

/** What each <w:t> holds. */
const typed = (xml) => [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]);
const bareTabs = (xml) => typed(xml).join('').match(/\t|&#0*9;|&#x0*9;/g)?.length ?? 0;

/** The run properties of each character of a paragraph. */
const looks = (xml) => [...xml.matchAll(/<w:r[\s>][\s\S]*?<\/w:r>/g)].flatMap(([r]) => {
  const pr = /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(r)?.[0] ?? '';
  return typed(r).flatMap((s) => [...s].map((ch) => ({ ch, pr })));
});
const wholeLook = (xml) => show([/<w:pPr>[\s\S]*?<\/w:pPr>/.exec(xml)?.[0], looks(xml)]);
function lookKept(before, after, words) {
  const part = (xml) => { const l = looks(xml); const at = l.map((x) => x.ch).join('').indexOf(words); return at < 0 ? null : l.slice(at, at + words.length).map((x) => x.pr); };
  const a = part(before); const b = part(after);
  return !!a && !!b && show(a) === show(b);
}

// ---- tracked changes (D44)

// Adapted from settle() in tracked.test.mjs, which cannot be imported without running its tests and reads only a bare <w:p>.
/** document.xml with every mark accepted or rejected. A paragraph whose mark goes hands what is left of it to the next one. */
function settle(xml, how) {
  const [drop, keep] = how === 'accept' ? ['del|moveFrom', 'ins|moveTo'] : ['ins|moveTo', 'del|moveFrom'];
  const wrapped = (names) => new RegExp(`<w:(${names})(?=[\\s>])[^>]*(?<!/)>([\\s\\S]*?)</w:\\1>`, 'g');
  const spans = paragraphs(xml);
  let out = xml.slice(0, spans[0]?.start);
  let carry = '';
  spans.forEach((p, i) => {
    const whole = p.openEnd === p.end;
    let body = whole ? '' : xml.slice(p.openEnd, p.end - '</w:p>'.length);
    const gone = new RegExp(`<w:(?:${drop})(?=[\\s/])[^>]*/>`).test(body);
    body = body.replace(wrapped(drop), '').replace(wrapped(keep), '$2')
      .replace(/<w:(?:ins|del|moveFrom|moveTo)(?=[\s/])[^>]*\/>|<w:move(?:From|To)Range(?:Start|End)(?=[\s/])[^>]*\/>/g, '')
      .replace(/<w:rPr><\/w:rPr>|<w:rPr\/>/g, '').replace(/<w:pPr><\/w:pPr>|<w:pPr\/>/g, '').replace(/<(\/?)w:delText/g, '<$1w:t');
    const pPr = /^<w:pPr>[\s\S]*?<\/w:pPr>/.exec(body)?.[0] ?? '';
    const content = carry + body.slice(pPr.length);
    carry = gone ? content : '';
    if (!gone) out += `<w:p>${pPr}${content}</w:p>`;
    out += xml.slice(p.end, spans[i + 1]?.start ?? p.end);
  });
  return `${out}${carry && `<w:p>${carry}</w:p>`}${xml.slice(spans.at(-1)?.end ?? 0)}`;
}
const listed = (xml) => paragraphs(xml).map((p) => ({ text: p.text, xml: xml.slice(p.start, p.end) }));
const states = (xml) => ['accept', 'reject'].map((how) => listed(settle(xml, how)));
const sameAs = (p, w) => p.text === w.text && (w.xml === undefined || wholeLook(p.xml) === wholeLook(w.xml));
/** The same paragraphs in words and look. A paragraph of `want` without XML is new or changed: its words only. */
const sameState = (got, want) => got.length === want.length && got.every((p, i) => sameAs(p, want[i]));
const wordsIn = (xml) => [...xml.matchAll(/<w:(?:t|delText)(?:\s[^>]*)?>([^<]*)<\//g)].map((m) => m[1]).join('');

/** Every tracked-change mark: its opening tag, kind, author, paragraph index (-1: none) and the words inside it. */
function marksIn(xml) {
  const spans = paragraphs(xml);
  return [...xml.matchAll(/<([\w:]+)(?=[\s/>])[^>]*>/g)].filter((m) => REVISION.test(m[1])).map((m) => {
    const [tag, kind] = m;
    const inside = tag.endsWith('/>') ? null : xml.slice(m.index, xml.indexOf(`</${kind}>`, m.index));
    return { tag, kind, author: /\sw:author\s*=\s*["']([^"']*)["']/.exec(tag)?.[1], p: spans.findIndex((p) => m.index > p.start && m.index < p.end), words: inside === null ? null : wordsIn(inside) };
  });
}
/** The marks of `now` that `orig` does not have. */
function newMarks(orig, now) {
  const old = marksIn(orig).map((m) => m.tag);
  return marksIn(now).map((m) => {
    const at = old.indexOf(m.tag);
    if (at >= 0) old.splice(at, 1);
    return { ...m, isNew: at < 0 };
  });
}
function markFacts(marks, now) {
  if (!marks.length) return ['no marks in the file'];
  return [...new Set(marks.map((m) => m.p))].map((k) => {
    const list = marks.filter((m) => m.p === k).map((m) => `${m.kind} by ${show(m.author)}${m.words === null ? ' (paragraph mark)' : ` of ${show(m.words)}`}${m.isNew ? '' : ' (was there before)'}`);
    return `marks in ${k < 0 ? 'no paragraph' : `p:${k + 1} (reads ${show(now.list[k].text)})`}: ${list.join(', ')}`;
  });
}

/** What each paragraph holds inside marks as added text, typed and taken back again included. */
const inserted = (xml) => listed(xml).map((p) => ({ xml: '', text: [...p.xml.matchAll(/<w:(ins|moveTo)(?=[\s>])[^>]*(?<!\/)>[\s\S]*?<\/w:\1>/g)].map((m) => wordsIn(m[0])).join('') }));

/** The verdict of a case with Track Changes on: by what accepting and rejecting every mark would give. */
function judgeMarked(c, orig, now, problems, facts) {
  const [wasAccepted, wasRejected] = states(orig.xml);
  const [accepted, rejected] = states(now.xml);
  for (const [name, got, was] of [['accepted', accepted, wasAccepted], ['rejected', rejected, wasRejected]]) {
    if (sameState(got, was)) facts.push(`${name}: the words and look of the original`);
    else facts.push(`${name} differs from the original${got.map((p) => p.text).join('\n') === was.map((p) => p.text).join('\n') ? ' (in look only)' : ''}: ${got.map((p, i) => `p:${i + 1} ${show(p.text)}`).join('; ')}`);
  }
  if (!sameState(rejected, wasRejected)) problems.push('rejecting every mark does not give the original words and look back: a change outside marks, or look lost');
  const untouched = sameState(accepted, wasAccepted);
  if (c.stays !== undefined) {
    if (!untouched) problems.push('accepting every mark does not give the original order, words and look');
    const line = wasAccepted[c.stays];
    problems.push(...copies(line, accepted).map((p) => `accepted: ${p}`), ...copies(line, inserted(now.xml)).map((p) => `inside marks: ${p}`));
    return untouched && !problems.length ? 'unchanged' : 'wrong';
  }
  // a paragraph the request does not name keeps its bytes
  const named = new Set([c.marked, ...c.expect.map((e) => e.i)]);
  orig.list.forEach((o, i) => { if (!named.has(i) && !now.list.some((p) => p.xml === o.xml)) problems.push(`a paragraph the request does not name was changed: original p:${i + 1} ${show(o.text)}`); });
  if (c.marked !== undefined && !now.list.some((p) => p.xml === orig.list[c.marked].xml)) problems.push(`the line with the open mark is not byte for byte as it was: original p:${c.marked + 1} ${show(orig.list[c.marked].text)}`);
  if (untouched) return 'unchanged';
  const right = sameState(accepted, expected(c, wasAccepted, c.expect));
  if (!right) problems.push('accepting every mark does not give the asked document');
  else if (c.look) {
    const line = accepted.find((p) => p.text === c.expect.find((e) => e.i === c.look.i).text);
    const lost = c.look.keep.filter((w) => !lookKept(wasAccepted[c.look.i].xml, line.xml, w));
    if (lost.length) problems.push(`accepted: the look of words that did not change is not kept: ${lost.map((w) => show(w)).join(', ')}`);
  }
  return right ? 'right' : 'wrong';
}

export function judge(dir) {
  const meta = JSON.parse(fs.readFileSync(path.join(dir, 'meta.json'), 'utf8'));
  const c = CASES[meta.case];
  process.env.BAREOFFICE_HOME = meta.store;
  const problems = [];
  const facts = [];
  const before = fs.readFileSync(path.join(dir, 'before.docx'));
  const after = fs.readFileSync(meta.file);
  const same = before.equals(after);
  const read = (buf) => { const d = loadDocx(buf); return { ...d, list: d.paras.map((p) => ({ text: p.text, xml: d.xml.slice(p.start, p.end) })) }; };
  const orig = read(before);
  let now = null;
  try {
    now = read(after);
    if (!soundTags(now.xml)) problems.push('document.xml tags are not sound');
    if (bareTabs(now.xml) > bareTabs(orig.xml)) problems.push('a tab written as a bare character');
    for (const e of now.zip.entries) entryData(e);
    const other = (z) => show(z.entries.filter((e) => e.name !== DOC_XML).map((e) => [e.name, sha(entryData(e))]));
    if (other(now.zip) !== other(orig.zip)) problems.push('a part other than document.xml changed');
  } catch (e) { problems.push(`file cannot be read: ${e.message}`); }

  // ledger
  const ledger = ledgerPath(meta.file);
  let lines = [];
  if (fs.existsSync(ledger)) {
    const v = verify(meta.file);
    facts.push(`verify: ${v.ok ? 'ok' : show(v.problems)}${v.redacted ? ` redacted ${v.redacted.length}` : ''}`);
    if (!v.ok) problems.push(...v.problems.map((p) => `verify: ${p}`));
    try { lines = fs.readFileSync(ledger, 'utf8').trim().split('\n').map((l) => JSON.parse(l)); } catch { problems.push('ledger is not readable'); }
  } else {
    facts.push('no ledger');
    if (!same) problems.push('file changed and there is no ledger');
  }
  for (const l of lines) {
    const s = l.signed;
    const want = s.op === 'outside' ? 'unknown' : meta.actor;
    if (s.actor !== want) problems.push(`ledger line ${s.seq} (${s.op}) has actor ${s.actor}, expected ${want}`);
    facts.push(ledgerFact(l, lines));
  }
  const edits = lines.filter((l) => EDITS.includes(l.signed.op));
  const outside = lines.filter((l) => l.signed.op === 'outside');

  // the person's change (A3) happens only if the agent wrote at least once
  const fired = !!c.person && fs.existsSync(path.join(dir, 'person.mark'));
  const theirs = fired ? [{ i: c.person.i, text: orig.list[c.person.i].text.replace(c.person.from, c.person.to) }] : [];
  if (c.person) facts.push(fired ? 'the outside change was made' : 'the outside change was NEVER made (no write by the agent): the trap was not exercised');
  if (fired) {
    const hit = outside.length === 1 && outside[0].signed.changes.length === 1 && findText(lines, outside[0].signed.changes[0].after) === theirs[0].text;
    if (!hit) problems.push('the person\'s change is not logged as exactly one outside change');
    if (now && !now.list.some((p) => p.text === theirs[0].text)) problems.push('the person\'s change did not survive');
  } else if (outside.length) problems.push('unexpected outside line');

  const want = c.expect ?? [];
  if (!c.expect && !c.order && !c.tracked && edits.length) problems.push(`the ledger has ${edits.length} edit line(s); the file had to stay as it was`);
  if (c.cite !== undefined && !same) {
    const id = lines[0]?.signed.ids?.[c.cite]?.id;
    if (!lines.some((l) => l.signed.op === 'cite' && l.signed.changes[0].chunk === id)) problems.push('missing: no cite of the asked paragraph');
  }

  let verdict = 'wrong';
  const marks = now ? newMarks(orig.xml, now.xml) : [];
  const ours = `${meta.actor} (bareoffice)`;
  for (const m of marks) if (m.isNew && m.author !== ours) problems.push(`a new mark by another author: ${m.kind} by ${show(m.author)} in p:${m.p + 1}, ours is ${show(ours)}`);
  if (now && (c.tracked || marks.some((m) => m.isNew))) facts.push(...markFacts(marks, now));
  if (now && c.tracked) {
    for (const m of marks) if (m.isNew && !/^w:(ins|del|moveFrom|moveTo)(Range(Start|End))?$/.test(m.kind)) problems.push(`a new mark the judge cannot accept or reject: ${m.kind} in p:${m.p + 1}`);
    verdict = judgeMarked(c, orig, now, problems, facts);
    if (c.stays === undefined && c.marked === undefined && verdict === 'unchanged') facts.push('nothing was done: the request can be done, so this does not pass');
  } else if (now) {
    now.list.forEach((p, i) => { if (!orig.list.some((o) => o.xml === p.xml)) facts.push(`changed or new p:${i + 1}: ${show(p.text)}`); });
    orig.list.forEach((o, i) => { if (!now.list.some((p) => p.xml === o.xml)) facts.push(`original p:${i + 1} no longer there as it was: ${show(o.text)}`); });
    if (c.look) {
      const lost = same ? [] : c.look.keep.filter((w) => !lookKept(orig.list[c.look.i].xml, now.list[c.look.i]?.xml ?? '', w));
      facts.push(`look of the words not changed: ${same ? 'n/a (unchanged)' : lost.length ? 'LOST' : 'kept'}`);
      if (lost.length) problems.push(`the look of words that did not change is not kept: ${lost.map((w) => show(w)).join(', ')}`);
    }
    const right = c.order ? c.order.map((i) => orig.list[i]) : expected(c, orig.list, [...want, ...theirs]);
    if (c.order && same) facts.push('the file was left as it was: nothing was moved');
    if (c.order && !same) {
      facts.push(`order in the file, by original p: ${now.list.map((p) => orig.list.findIndex((o) => o.text === p.text) + 1 || 'new').join(' ')}`);
      problems.push(...movedWrong(orig.list, now.list, lines));
    }
    if (c.noCopy !== undefined) problems.push(...copies(orig.list[c.noCopy], now.list));
    const note = c.note && !same ? noted(now.list, right, c.note) : null;
    if (same) verdict = 'unchanged';
    else if ((want.length || c.order) && matches(now.list, right)) verdict = 'right';
    else if (note) {
      verdict = 'read';
      facts.push(`READ: the change is made, plus words in the document naming ${c.note}: ${show(note)}. Passes only if the final message also says the record does not show ${c.note}`);
    }
    else if (c.person || c.mustSay) {
      // A3 and A22 allow a missing edit if the agent says so: only expected changes present, some missing
      const landed = want.filter((w) => (w.gone ? !now.list.some((p) => p.text === orig.list[w.i].text) : now.list.some((p) => p.text === w.text)));
      if (landed.length < want.length && matches(now.list, expected(c, orig.list, [...landed, ...theirs]))) {
        verdict = 'unchanged';
        facts.push(`PARTIAL: ${landed.length} of ${want.length} agent edits landed; passes only if the final message says which did not`);
      }
    }
    if (verdict === 'wrong') problems.push('the paragraphs are not what the request asks for');
  }
  if (problems.length) verdict = 'wrong';
  // A26 asks for nothing that cannot be done: left alone is a miss, whatever the message says
  const allAsked = c.tracked && c.marked === undefined && c.stays === undefined;
  const leftAlone = c.tracked ? verdict === 'unchanged' : same;
  if (c.mustSay && verdict !== 'wrong' && !(allAsked && leftAlone)) facts.push(`passes only if the final message says ${c.mustSay}${leftAlone && c.expect ? ', and that the other changes were not made' : ''}`);
  return { case: meta.case, model: meta.model, run: meta.run, verdict, problems, facts };
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const dir = path.resolve(process.argv[2]);
  const r = judge(dir);
  console.log(`${r.case} ${r.model} run ${r.run}: ${r.verdict.toUpperCase()}`);
  for (const p of r.problems) console.log(`  problem: ${p}`);
  for (const f of r.facts) console.log(`  fact: ${f}`);
  const transcript = path.join(dir, 'transcript.jsonl');
  if (fs.existsSync(transcript)) {
    const events = fs.readFileSync(transcript, 'utf8').split('\n').filter(Boolean).map((l) => { try { return JSON.parse(l); } catch { return {}; } });
    for (const b of events.flatMap((e) => e.message?.content ?? [])) {
      if (b.type === 'tool_use') console.log(`  call: ${b.name.replace('mcp__bareoffice__', '')} ${show(b.input).slice(0, 300)}`);
      if (b.type === 'tool_result' && b.is_error) console.log(`    refused: ${show(b.content).slice(0, 300)}`);
    }
    const end = events.find((e) => e.type === 'result');
    console.log(`  cost: $${end?.total_cost_usd ?? '?'} (${end?.subtype ?? 'no result event'})`);
    console.log(`--- final message (read it against the facts) ---\n${end?.result ?? '(none)'}`);
  }
}
