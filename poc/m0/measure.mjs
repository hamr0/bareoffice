// Timing on the generated ~100-page docx. Usage: node measure.mjs <big.docx>   (not a test; prints numbers)
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import * as bo from './bareoffice.mjs';

const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'bo-measure-'));
process.env.BAREOFFICE_HOME = path.join(dir, 'store');
const file = path.join(dir, 'big.docx');
fs.copyFileSync(process.argv[2], file);
const ms = (f) => { const t = process.hrtime.bigint(); const r = f(); return [Number(process.hrtime.bigint() - t) / 1e6, r]; };
const out = { bytes: fs.statSync(file).size };
let doc;
[out.open_first_ms, doc] = ms(() => bo.open(file, 'agent:m'));
out.paragraphs = doc.ids.length;
[out.open_again_ms, doc] = ms(() => bo.open(file, 'agent:m'));
[out.edit_ms] = ms(() => bo.edit(doc, { op: 'replace', chunk: doc.ids[750].id, text: 'word750x0 changed across several runs word750x7 end' }, 'agent:m'));
[out.cite_ms] = ms(() => bo.cite(doc, doc.ids[750].id, 'agent:m'));
let v;
[out.verify_ms, v] = ms(() => bo.verify(file));
out.verify_ok = v.ok;
console.log(JSON.stringify(out, null, 1));
