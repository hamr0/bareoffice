// Can `check` fail? Accept and reject are simulated here on tracked.docx. The simulator is our reading of ECMA-376,
// not Word: it proves nothing about what Word does.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync, spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { readZip, entryData, replaceEntry } from '../../src/zip.js';
import { DOC_XML, paragraphs } from '../../src/docx.js';
import { tmp, makeZip } from '../../test/helpers.js';
import { make, check, part, switchedOn } from './tracked.mjs';

const script = fileURLToPath(new URL('./tracked.mjs', import.meta.url));

/** Accept or reject every mark. A paragraph whose mark goes hands what is left of it to the next one. */
function settle(xml, how) {
  const drop = how === 'accept' ? 'del' : 'ins';
  const keep = how === 'accept' ? 'ins' : 'del';
  let carry = '';
  const out = xml.replace(/<w:p>.*?<\/w:p>/gs, (p) => {
    const gone = new RegExp(`<w:${drop} [^>]*/>`).test(p);
    const body = p.slice('<w:p>'.length, -'</w:p>'.length)
      .replace(new RegExp(`<w:${drop} [^>]*[^/]>.*?</w:${drop}>`, 'gs'), '')
      .replace(new RegExp(`<w:${keep} [^>]*[^/]>(.*?)</w:${keep}>`, 'gs'), '$1')
      .replace(/<w:(?:ins|del) [^>]*\/>/g, '').replace('<w:rPr></w:rPr>', '').replace('<w:pPr></w:pPr>', '')
      .replace(/w:delText/g, 'w:t');
    const pPr = /^<w:pPr>.*?<\/w:pPr>/s.exec(body)?.[0] ?? '';
    const content = carry + body.slice(pPr.length);
    carry = '';
    if (gone) { carry = content; return ''; }
    return `<w:p>${pPr}${content}</w:p>`;
  });
  assert.equal(carry, '', 'a removed paragraph mark with no paragraph after it');
  return out;
}

const folder = path.join(tmp(), 'set');
make(folder);
const read = (name) => fs.readFileSync(path.join(folder, name));
const marked = part(read('tracked.docx'));
const right = { accepted: settle(marked, 'accept'), rejected: settle(marked, 'reject') };
const put = (name, xml) => fs.writeFileSync(path.join(folder, `${name}.docx`), replaceEntry(readZip(read('tracked.docx')), DOC_XML, Buffer.from(xml)));
const reset = () => { put('accepted', right.accepted); put('rejected', right.rejected); };

test('the simulated accept and reject pass, and the command exits 0', () => {
  reset();
  const out = execFileSync(process.execPath, [script, 'check', folder], { encoding: 'utf8' });
  assert.match(out, /^PASS accepted\.docx$/m);
  assert.match(out, /^PASS rejected\.docx$/m);
});

const broken = [
  ['one word wrong', 'accepted', (x) => x.replace('kitchen', 'kitchens'), /text ".*kitchens.*plain\.docx ".*kitchen /],
  ['bold of one word lost', 'rejected', (x) => x.replace('<w:rPr><w:b/></w:rPr>', ''), /look of .* is "", before\.docx "<w:rPr <w:b>>"/],
  ['a colour changed', 'accepted', (x) => x.replace('1F4E79', '1F4E7A'), /look of .*1F4E7A.*1F4E79/],
  ['a tab lost', 'rejected', (x) => x.replace('<w:tab/>', ''), /text "Name:", before\.docx "Name:\\t"/],
  ['an extra empty paragraph', 'rejected', (x) => x.replace('<w:sectPr>', '<w:p/><w:sectPr>'), /extra "", before\.docx has none/],
  ['a paragraph missing', 'accepted', (x) => x.replace(/<w:p><w:r><w:t[^>]*>Untouched line 3 .*?<\/w:p>/, ''), /missing plain\.docx paragraph \d+ "Untouched line 3/],
  ['alignment lost', 'rejected', (x) => x.replace('<w:jc w:val="center"/>', ''), /paragraph properties "", before\.docx "<w:pPr <w:jc w:val=center>>"/],
  ['a mark left in', 'accepted', (x) => x.replace('<w:p>', '<w:p><w:ins w:id="9" w:author="a"><w:r><w:t></w:t></w:r></w:ins>'), /1 revision marks left: w:ins/],
  ['nothing accepted', 'accepted', () => marked, /nothing was accepted or rejected/],
];
for (const [what, file, hurt, says] of broken) {
  test(`check fails on ${what}`, () => {
    reset();
    const xml = hurt(right[file]);
    assert.notEqual(xml, right[file], 'the damage did not apply');
    put(file, xml);
    const run = spawnSync(process.execPath, [script, 'check', folder], { encoding: 'utf8' });
    assert.equal(run.status, 1);
    assert.match(run.stdout, says);
    assert.match(run.stdout, new RegExp(`^FAIL ${file}\\.docx$`, 'm'));
  });
}

test('what a Word save may change is not a failure; the paragraph mark look is only a note', () => {
  reset();
  put('accepted', right.accepted.replace('<w:p>', '<w:p w:rsidR="00AA"><w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:proofErr w:type="spellStart"/><w:bookmarkStart w:id="0" w:name="_GoBack"/><w:bookmarkEnd w:id="0"/>')
    .replace('<w:rPr><w:b/></w:rPr><w:t', '<w:rPr><w:b/><w:lang w:val="en-GB"/></w:rPr><w:t'));
  const { ok, lines } = check(folder);
  assert.equal(ok, true, lines.join('\n'));
  assert.ok(lines.some((l) => l.startsWith('note accepted.docx paragraph 1: paragraph mark look')));
});

test('the marks: unique ids, the switch in its place, a settings part added when there is none', () => {
  const ids = [...marked.matchAll(/w:id="(\d+)"/g)].map((m) => m[1]);
  assert.equal(new Set(ids).size, ids.length);
  assert.match(part(read('tracked.docx'), 'word/settings.xml'), /<w:proofState [^>]*\/><w:trackRevisions\/><w:defaultTabStop/);
  const base = readZip(read('before.docx'));
  const bare = makeZip(base.entries.filter((e) => e.name !== 'word/settings.xml').map((e) => ({ name: e.name, data: entryData(e) })));
  const added = switchedOn(bare, part(bare));
  assert.match(part(added, 'word/settings.xml'), /<w:trackRevisions\/>/);
  assert.match(part(added, '[Content_Types].xml'), /PartName="\/word\/settings\.xml"/);
});

test('make overwrites nothing, and a struck-out paragraph with a tab reads as nothing', () => {
  assert.throws(() => make(folder), /not overwritten/);
  const struck = paragraphs(marked).filter((p) => /<w:del [^>]*\/>/.test(marked.slice(p.start, p.end)));
  assert.ok(struck.some((p) => marked.slice(p.start, p.end).includes('<w:tab/>')), 'no struck-out paragraph has a tab');
  assert.deepEqual(struck.map((p) => p.text), struck.map(() => ''));
});
