// node examples/demo.js <some.docx>
// Walks through bareoffice on a COPY of your document, with a throwaway store. Your file is never touched.
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import * as bo from '../src/index.js';
import { readZip, entryData, replaceEntry } from '../src/zip.js';
import { DOC_XML, paragraphs, replaceText } from '../src/docx.js';
import { report } from './verify.js';

if (!process.argv[2]) { console.error('usage: node examples/demo.js <some.docx>'); process.exit(2); }
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'bareoffice-demo-'));
const home = path.join(tmp, 'home');
process.env.BAREOFFICE_HOME = home;
const doc = path.join(tmp, path.basename(process.argv[2]));
fs.copyFileSync(path.resolve(process.argv[2]), doc);
const file = fs.realpathSync(doc);
const ledger = `${home}${file}.jsonl`;
const A = { actor: 'agent:demo' };
const ledgerLines = () => fs.readFileSync(ledger, 'utf8').trim().split('\n');
const short = (t) => (t.length > 100 ? `${t.slice(0, 40)} ... ${t.slice(-50)}` : t);
const step = (n, s) => console.log(`\n${n}. ${s}`);
let bad = 0;
const check = (ok, s) => { console.log(`   ${ok ? '✓' : '✗'} ${s}`); if (!ok) bad += 1; };

step(1, 'Open the document (a copy of yours). bareoffice gives every paragraph an ID and starts its ledger.');
const d = bo.open(file, A);
check(fs.existsSync(ledger), `ledger created: ${ledger}`);
console.log(`   ${ledgerLines().length} line(s) so far; ${d.ids.length} paragraphs have IDs`);

step(2, 'Change one paragraph.');
const texty = paragraphs(docXmlOf(file)).flatMap((p, k) => (p.text.length >= 10 ? [k] : [])); // skip empty and tiny paragraphs
const at = texty[0];
const before = paragraphs(docXmlOf(file))[at].text;
const after = `${before} (edited by the demo)`;
bo.edit(d, { op: 'replace', chunk: d.ids[at].id, text: after }, A);
console.log(`   before: ${short(before)}\n   after:  ${short(after)}`);
const line = JSON.parse(ledgerLines().at(-1)).signed;
check(true, `ledger line ${line.seq}: who=${line.actor}  op=${line.op}  paragraph=${line.changes[0].addr} (${line.changes[0].chunk})`);

step(3, 'Verify: is the ledger intact and does it match the document?');
if (!report(file).ok) bad += 1;

step(4, 'Tamper: flip one character in an older ledger line (its timestamp), then verify.');
const good = fs.readFileSync(ledger, 'utf8');
const lines = good.split('\n');
lines[1] = lines[1].replace(/"ts":"(\d)/, (m, c) => `"ts":"${c === '9' ? '8' : '9'}`);
fs.writeFileSync(ledger, lines.join('\n'));
const tampered = bo.verify(file);
check(!tampered.ok, 'verify catches it:');
for (const p of tampered.problems) console.log(`      ${p}`);
fs.writeFileSync(ledger, good);
check(bo.verify(file).ok, 'restored the ledger; verify passes again');

step(5, 'Change the document behind bareoffice\'s back (rewrite one paragraph directly inside the .docx), then open again.');
const z = readZip(fs.readFileSync(file));
const xml = docXmlOf(file);
const target = paragraphs(xml)[texty[1]];
const sneaky = `${target.text} (changed by someone else)`;
fs.writeFileSync(file, replaceEntry(z, DOC_XML, Buffer.from(replaceText(xml, target, sneaky))));
check(!bo.verify(file).ok, 'verify notices the document changed outside bareoffice');
bo.open(file, A);
const out = JSON.parse(ledgerLines().at(-2)).signed;
const ch = out.changes[0];
check(out.op === 'outside' && out.actor === 'unknown', `logged as op=${out.op}, actor=${out.actor}, paragraph=${ch.addr}`);
console.log(`   before: ${short(target.text)}\n   after:  ${short(sneaky)}`);
check(bo.verify(file).ok, 'verify passes again: the change is now on the record');

step(6, 'Redact: blank the stored text of the edit from step 2 (the ledger keeps only its hash).');
const raw = ledgerLines().map((l) => JSON.parse(l));
const key = `sha256:${raw[1].signed.changes[0].after.slice(7)}`;
raw[1].text[key] = '';
fs.writeFileSync(ledger, `${raw.map((l) => JSON.stringify(l)).join('\n')}\n`);
if (!report(file).ok) bad += 1; // passes, and lists what is redacted

console.log(`\n${bad ? `✗ ${bad} step(s) did not behave as expected` : '✓ all steps behaved as expected'}`);
console.log(`\nTry it yourself. Everything is in: ${tmp}`);
console.log(`  open the ledger in an editor: ${ledger}`);
console.log(`  change something in it, then run: BAREOFFICE_HOME=${home} node examples/verify.js ${file}`);
process.exit(bad ? 1 : 0);

function docXmlOf(f) {
  const z = readZip(fs.readFileSync(f));
  return entryData(z.entries.find((e) => e.name === DOC_XML)).toString('utf8');
}
