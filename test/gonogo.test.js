// Module 0 go/no-go tests (PRD section 5). Each uses its own BAREOFFICE_HOME in a temp dir.
// Tests 1 and 2 on LibreOffice need `soffice` and skip without it; real Word files come from REAL_DIR and skip when absent.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { generateKeyPairSync, sign } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import * as bo from '../src/index.js';
import { readZip, entryData, replaceEntry } from '../src/zip.js';
import { paragraphs } from '../src/docx.js';
import { A, sha, tmp, sandbox, docXml, logPath, logLines, rawLines, fixture } from './helpers.js';

const REAL_DIR = process.env.REAL_DIR;
const REAL = REAL_DIR ? ['manual', 'dwi', 'arabic', 'resume'].map((n) => path.join(REAL_DIR, `${n}.docx`)).filter((f) => fs.existsSync(f)) : [];
const HAVE_SOFFICE = (() => { try { execFileSync('soffice', ['--version'], { stdio: 'pipe' }); return true; } catch { return false; } })();
const LO = tmp(); // LibreOffice profile dir
const lo = HAVE_SOFFICE ? {} : { skip: 'soffice (LibreOffice) not installed' };

function soffice(to, input, outdir) {
  fs.mkdirSync(outdir, { recursive: true });
  execFileSync('soffice', [`-env:UserInstallation=file://${LO}`, '--headless', '--convert-to', to, '--outdir', outdir, input], { stdio: 'pipe', timeout: 120000 });
  return path.join(outdir, `${path.basename(input, path.extname(input))}.${to.split(':')[0]}`);
}

// ---------------------------------------------------------------- 1. edit in place
/** Edit one multi-run paragraph; return facts about what else moved. */
function editInPlace(src, pick) {
  const { dir, file } = sandbox(src);
  const before = fs.readFileSync(file);
  const beforeXml = docXml(file);
  const doc = bo.open(file, A);
  const paras = paragraphs(beforeXml);
  const i = pick(paras);
  assert.ok(i >= 0, 'no suitable paragraph');
  const oldText = paras[i].text;
  const b = paras[i].segs.filter((s) => s.kind === 't')[0].b; // end of first run
  const newText = `${oldText.slice(0, b - 2)}ZZ QQ${oldText.slice(b + 2)}`; // spans the run boundary
  bo.edit(doc, { op: 'replace', chunk: doc.ids[i].id, text: newText }, A);
  const after = fs.readFileSync(file);
  const zb = readZip(before); const za = readZip(after);
  const rpr = (xml, p) => xml.slice(p.start, p.end).match(/<w:rPr>[\s\S]*?<\/w:rPr>/g) ?? [];
  const pNew = paragraphs(docXml(file))[i];
  // Per run: characters outside the changed span [lo, hi) must still sit in their own run.
  const oldRuns = paras[i].segs.filter((s) => s.kind === 't');
  const newRuns = pNew.segs.filter((s) => s.kind === 't');
  let lo = 0; while (lo < oldText.length && lo < newText.length && oldText[lo] === newText[lo]) lo += 1;
  let suf = 0; while (suf < oldText.length - lo && suf < newText.length - lo && oldText.at(-1 - suf) === newText.at(-1 - suf)) suf += 1;
  const hi = oldText.length - suf;
  const ownership = oldRuns.length === newRuns.length ? oldRuns.map((o, k) => {
    const keepL = oldText.slice(o.a, Math.max(o.a, Math.min(o.b, lo)));
    const keepR = oldText.slice(Math.min(o.b, Math.max(o.a, hi)), o.b);
    const t = newRuns[k].text;
    return t.startsWith(keepL) && t.length >= keepL.length + keepR.length && t.endsWith(keepR)
      ? t.slice(keepL.length, t.length - keepR.length) : null;
  }) : null;
  return {
    dir, file, newText, oldText, oldRunCount: oldRuns.length, ownership, repl: newText.slice(lo, newText.length - suf),
    runTexts: newRuns.map((r) => r.text),
    sameNames: JSON.stringify(zb.entries.map((e) => e.name)) === JSON.stringify(za.entries.map((e) => e.name)),
    otherEntriesIdentical: zb.entries.filter((e) => e.name !== 'word/document.xml')
      .every((e) => Buffer.compare(e.local, za.entries.find((x) => x.name === e.name).local) === 0),
    otherCentralIdentical: zb.entries.filter((e) => e.name !== 'word/document.xml')
      .every((e) => Buffer.compare(e.central.subarray(0, 42), za.entries.find((x) => x.name === e.name).central.subarray(0, 42)) === 0),
    rprSame: JSON.stringify(rpr(docXml(file), pNew)) === JSON.stringify(rpr(beforeXml, paragraphs(beforeXml)[i])),
    verified: bo.verify(file),
    txt: fs.readFileSync(soffice('txt:Text', file, path.join(dir, 'txt')), 'utf8'),
  };
}
const multiRun = (paras) => paras.findIndex((p) => p.leaf && p.segs.every((s) => s.kind === 't')
  && p.segs.filter((s) => s.kind === 't').length >= 2 && p.segs[0].text.length >= 4 && p.segs[1].text.length >= 4);

for (const [name, src, pick, skip] of [
  ['fixture', () => fixture('fixture'), (ps) => ps.findIndex((p) => p.text.startsWith('The quick brown fox')), lo],
  ['real manual.docx', () => REAL[0], multiRun, REAL[0] ? lo : { skip: 'REAL_DIR not set' }],
]) {
  test(`1. edit in place: ${name}`, { timeout: 120000, ...skip }, () => {
    const r = editInPlace(src(), pick);
    assert.ok(r.sameNames, 'zip entry list changed');
    assert.ok(r.otherEntriesIdentical, 'another entry local record changed');
    assert.ok(r.otherCentralIdentical, 'another entry central record changed');
    assert.ok(r.rprSame, 'run formatting (<w:rPr>) sequence changed');
    assert.ok(r.oldRunCount >= 2, 'the edited paragraph must have several runs');
    assert.ok(r.ownership, 'run count changed, or text outside the changed span moved to another run');
    assert.equal(r.ownership.join(''), r.repl, 'the new characters are not exactly the changed span');
    assert.equal(r.runTexts.join(''), r.newText);
    assert.deepEqual(r.verified, { ok: true, problems: [] });
    assert.ok(r.txt.includes(r.newText), 'LibreOffice text output lacks the new sentence');
    assert.ok(!r.txt.includes(r.oldText) || r.oldText === r.newText, 'old sentence still present');
  });
}

// ---------------------------------------------------------------- 2. outside edit = one clean change
/** Change one word of the first long text node in an .odt (own zip code), return the word's new form. */
function oneWordInOdt(odt) {
  const z = readZip(fs.readFileSync(odt));
  const xml = entryData(z.entries.find((e) => e.name === 'content.xml')).toString('utf8');
  const body = xml.indexOf('<office:body');
  const re = />([^<>&]{20,})</g; re.lastIndex = body;
  for (let m = re.exec(xml); m; m = re.exec(xml)) {
    const w = /\S{4,}/.exec(m[1]);
    if (!w) continue;
    const at = m.index + 1 + w.index;
    const edited = `${xml.slice(0, at)}${w[0]}Q${xml.slice(at + w[0].length)}`;
    fs.writeFileSync(odt, replaceEntry(z, 'content.xml', Buffer.from(edited)));
    return { old: w[0], now: `${w[0]}Q` };
  }
  throw new Error('no text node to edit');
}
/** Open with bareoffice, let LibreOffice rewrite the file, open again; return the outside line. */
function outsideLine(src, rewrite) {
  const { dir, file } = sandbox(src);
  const first = bo.open(file, A);
  const info = rewrite(dir, file);
  const v = bo.verify(file);
  const second = bo.open(file, A);
  const lines = logLines(file);
  const outside = lines.filter((l) => l.op === 'outside');
  assert.equal(outside.length, 1, 'expected exactly one outside line');
  assert.equal(lines.at(-1).op, 'open');
  assert.equal(outside[0].actor, 'unknown');
  const afterTexts = bo.history(file).find((e) => e.op === 'outside').changes.map((c) => c.after_text ?? '');
  return { v, outside: outside[0], afterTexts, info, file, before: first.ids.length, after: second.ids.length, afterVerify: bo.verify(file) };
}
const resave = (dir, file) => { fs.copyFileSync(soffice('docx:MS Word 2007 XML', file, path.join(dir, 'rs')), file); };
const oneWord = (dir, file) => {
  const odt = soffice('odt', file, path.join(dir, 'odt'));
  const info = oneWordInOdt(odt);
  fs.copyFileSync(soffice('docx:MS Word 2007 XML', odt, path.join(dir, 'back')), file);
  return info;
};

const table = [];
for (const [name, src] of [['fixture', () => fixture('fixture')], ...REAL.map((f) => [`real ${path.basename(f)}`, () => f])]) {
  test(`2. outside edit: ${name}`, { timeout: 300000, ...lo }, () => {
    const noop = outsideLine(src(), resave);
    const one = outsideLine(src(), oneWord);
    assert.equal(noop.v.ok, false, 'verify must fail after outside rewrite');
    assert.equal(one.v.ok, false, 'verify must fail after outside rewrite');
    assert.deepEqual(one.afterVerify, { ok: true, problems: [] }, 'verify clean after re-open');
    // The edited word must be among the logged changes.
    const hit = one.afterTexts.filter((t) => t.includes(one.info.now));
    table.push({ file: name, paragraphs: noop.before, noop_changes: noop.outside.changes.length, oneword_changes: one.outside.changes.length, edited_word_logged: hit.length });
    console.log(`TABLE ${JSON.stringify(table.at(-1))}`);
    assert.ok(hit.length >= 1, 'the edited word is not in any logged change');
    // Upper bounds: "one clean change" must not be satisfiable by logging hundreds.
    assert.ok(noop.outside.changes.length <= 2, `a plain re-save logged ${noop.outside.changes.length} changes`);
    assert.ok(one.outside.changes.length <= noop.outside.changes.length + 1, `one word logged ${one.outside.changes.length} changes, re-save alone ${noop.outside.changes.length}`);
    if (name === 'fixture') {
      assert.equal(noop.outside.changes.length, 0);
      assert.equal(one.outside.changes.length, 1);
    }
  });
}

// ---------------------------------------------------------------- 3. tamper is caught
test('3. tamper is caught', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[3].id, text: 'one' }, A);
  bo.edit(doc, { op: 'replace', chunk: doc.ids[4].id, text: 'two' }, A);
  bo.cite(doc, doc.ids[3].id, 'one', A);
  const lp = logPath(file);
  const good = fs.readFileSync(lp, 'utf8');
  const lines = good.trim().split('\n');
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] }, 'clean log must verify');
  const has = (re) => bo.verify(file).problems.some((p) => re.test(p));

  // a. flip one byte inside an old line (a digit of its timestamp: still valid JSON)
  const flipped = lines.slice();
  flipped[1] = flipped[1].replace(/"ts":"(\d)/, (m, d) => `"ts":"${d === '9' ? '8' : '9'}`);
  assert.notEqual(flipped[1], lines[1]);
  fs.writeFileSync(lp, `${flipped.join('\n')}\n`);
  assert.equal(bo.verify(file).ok, false);
  assert.ok(has(/line 2: bad signature/), 'flipped byte: signature not flagged');
  assert.ok(has(/line 3: prev hash/), 'flipped byte: chain break not flagged');

  // b. delete a middle line
  fs.writeFileSync(lp, `${[lines[0], lines[1], ...lines.slice(3)].join('\n')}\n`);
  assert.equal(bo.verify(file).ok, false);
  assert.ok(has(/line 3: seq is 3, expected 2/), 'deleted line: seq gap not flagged');
  assert.ok(has(/line 3: prev hash/), 'deleted line: chain break not flagged');

  // c. append a line (valid chain, valid root) signed with another key
  const last = JSON.parse(lines.at(-1));
  const body = {
    seq: last.signed.seq + 1, prev: `sha256:${sha(JSON.stringify(last.signed) + last.sig)}`, ts: new Date().toISOString(), actor: 'agent:evil', op: 'open',
    changes: [], root_before: last.signed.root_after, root_after: last.signed.root_after, file_after: last.signed.file_after,
  };
  const other = generateKeyPairSync('ed25519').privateKey;
  const forged = JSON.stringify({ signed: body, sig: `ed25519:${sign(null, Buffer.from(JSON.stringify(body)), other).toString('base64')}`, text: {} });
  fs.writeFileSync(lp, `${good}${forged}\n`);
  const v = bo.verify(file);
  assert.deepEqual(v.problems, [`line ${last.signed.seq + 2}: bad signature`], 'forged line: exactly the signature problem expected');
  fs.writeFileSync(lp, good);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });

  // d. hand-edit the chunk list in the first line (swap two IDs): the root covers IDs, and so does the signature
  const raw = rawLines(file);
  [raw[0].signed.ids[0].id, raw[0].signed.ids[1].id] = [raw[0].signed.ids[1].id, raw[0].signed.ids[0].id];
  fs.writeFileSync(lp, `${raw.map((l) => JSON.stringify(l)).join('\n')}\n`);
  assert.ok(has(/line 1: the chunk list does not hash to root_after/), 'edited chunk list not flagged against the root');
  assert.ok(has(/line 1: bad signature/), 'edited chunk list not flagged by the signature');
  assert.throws(() => bo.open(file, A), /ledger does not replay/, 'open must refuse a ledger whose chunk list was edited');
});

// ---------------------------------------------------------------- 4. IDs survive
test('4. IDs survive an insert above; history follows the chunk', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const id17 = doc.ids[16].id;
  const t0 = paragraphs(docXml(file))[16].text;
  bo.edit(doc, { op: 'insertBefore', chunk: id17, text: 'A new paragraph above the 17th.' }, A);
  assert.equal(doc.ids[17].id, id17, '17th paragraph lost its ID');
  assert.equal(paragraphs(docXml(file))[17].text, t0);
  bo.edit(doc, { op: 'replace', chunk: id17, text: `${t0} Edited once.` }, A);
  const reopened = bo.open(file, A); // a fresh open must keep the same IDs
  assert.equal(reopened.ids[17].id, id17);
  bo.edit(reopened, { op: 'replace', chunk: id17, text: `${t0} Edited twice.` }, A);
  const h = bo.history(file, id17);
  assert.deepEqual(h.map((e) => e.op), ['replace', 'replace']);
  assert.deepEqual(h.map((e) => e.seq), [...h.map((e) => e.seq)].sort((a, b) => a - b));
  assert.equal(h[0].changes[0].before_text, t0);
  assert.equal(h[0].changes[0].after_text, `${t0} Edited once.`);
  assert.equal(h[1].changes[0].before_text, `${t0} Edited once.`);
  assert.equal(h[1].changes[0].after_text, `${t0} Edited twice.`);
  assert.equal(h[1].changes[0].addr, 'p:18'); // the address moved, the ID did not
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});

// ---------------------------------------------------------------- extras: cite, outside diff shapes
test('cite proof checks, and fails when anything is altered', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  for (const k of [0, 1, 7, doc.ids.length - 1]) {
    const text = paragraphs(docXml(file))[k].text;
    const c = bo.cite(doc, doc.ids[k].id, text.slice(1, 6), A);
    assert.equal(bo.checkCite(c), true);
    assert.equal(bo.checkCite({ ...c, chunk: 'pdeadbeef' }), false);
    assert.equal(bo.checkCite({ ...c, index: c.index ^ 1 }), false);
    assert.equal(bo.checkCite({ ...c, text: 'other text', quote: 'other' }), false);
  }
});

test('outside diff: deleted, inserted and edited paragraphs keep the right IDs', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const ids = doc.ids.map((x) => x.id);
  // Behind bareoffice's back: delete paragraph 3, edit paragraph 10, insert one after paragraph 20 (using the draft docx helpers).
  const z = readZip(fs.readFileSync(file));
  let xml = entryData(z.entries.find((e) => e.name === 'word/document.xml')).toString('utf8');
  const ps = paragraphs(xml);
  const cut = (p, s) => { xml = xml.slice(0, p.start) + s + xml.slice(p.end); };
  cut(ps[20], `${xml.slice(ps[20].start, ps[20].end)}<w:p><w:r><w:t>sneaked in</w:t></w:r></w:p>`);
  cut(ps[10], `<w:p><w:r><w:t>edited ten</w:t></w:r></w:p>`);
  cut(ps[3], '');
  fs.writeFileSync(file, replaceEntry(z, 'word/document.xml', Buffer.from(xml)));
  const again = bo.open(file, A);
  const out = logLines(file).at(-2);
  assert.equal(out.op, 'outside');
  assert.equal(out.changes.length, 3);
  assert.equal(again.ids.length, ids.length);
  assert.ok(!again.ids.some((x) => x.id === ids[3]), 'deleted chunk still has an ID');
  assert.equal(again.ids.find((x) => x.id === ids[10]).h, sha('edited ten'));
  assert.equal(ids.filter((id) => again.ids.some((x) => x.id === id)).length, ids.length - 1);
});

test('outside diff: a delete near the top and an insert near the bottom are exactly 2 changes', () => {
  const { file } = sandbox(fixture('fixture'));
  const doc = bo.open(file, A);
  const ids = doc.ids.map((x) => x.id);
  const z = readZip(fs.readFileSync(file));
  let xml = entryData(z.entries.find((e) => e.name === 'word/document.xml')).toString('utf8');
  const ps = paragraphs(xml);
  const gone = ps[2].text;
  xml = xml.slice(0, ps[28].end) + '<w:p><w:r><w:t>sneaked in low</w:t></w:r></w:p>' + xml.slice(ps[28].end);
  xml = xml.slice(0, ps[2].start) + xml.slice(ps[2].end);
  fs.writeFileSync(file, replaceEntry(z, 'word/document.xml', Buffer.from(xml)));
  const again = bo.open(file, A);
  const out = logLines(file).at(-2);
  assert.equal(out.op, 'outside');
  assert.equal(out.changes.length, 2, `expected delete + insert only, got ${out.changes.length}`);
  const del = out.changes.find((c) => c.after === null);
  const ins = out.changes.find((c) => c.before === null);
  assert.equal(del.chunk, ids[2]);
  assert.equal(del.before, `sha256:${sha(gone)}`);
  assert.equal(ins.after, `sha256:${sha('sneaked in low')}`);
  const kept = ids.filter((id) => again.ids.some((x) => x.id === id));
  assert.equal(kept.length, ids.length - 1, 'every other paragraph keeps its ID');
  assert.deepEqual(kept, ids.filter((_, k) => k !== 2), 'surviving IDs keep their order');
  assert.equal(again.ids.length, ids.length);
  assert.deepEqual(bo.verify(file), { ok: true, problems: [] });
});
