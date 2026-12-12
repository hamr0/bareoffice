// node examples/verify.js <doc.docx>   (set BAREOFFICE_HOME if the ledger is not in ~/.bareoffice)
import path from 'node:path';
import * as bo from '../src/index.js';

/** Print what verify found; exit 1 when it is not ok. @param {string} file */
export function report(file) {
  const v = bo.verify(file);
  console.log(v.ok ? '   ✓ verify: the ledger is intact and matches the document' : '   ✗ verify failed');
  for (const p of v.problems) console.log(`      problem: ${p}`);
  for (const r of v.redacted ?? []) console.log(`      redacted: line ${r.line}, text for ${r.hash.slice(0, 19)}… is blank or removed (allowed, not tampering)`);
  return v;
}

if (process.argv[1] && path.resolve(process.argv[1]) === path.resolve(import.meta.filename)) {
  if (!process.argv[2]) { console.error('usage: node examples/verify.js <doc.docx>'); process.exit(2); }
  process.exit(report(path.resolve(process.argv[2])).ok ? 0 : 1);
}
