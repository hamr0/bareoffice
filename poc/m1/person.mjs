// Part A, A3: "a person" saves a change to another paragraph, without bareoffice. Loaded by server.mjs (M1_AFTER_FIRST_WRITE),
// so it happens right after the agent's first write and before its second, whether the two are one call or two.
import fs from 'node:fs';
import { loadDocx, DOC_XML, replaceText } from '../../src/docx.js';
import { replaceEntry } from '../../src/zip.js';
import { CASES } from './cases.mjs';

export function afterWrite(file) {
  const { i, from, to } = CASES.A3.person;
  const { zip, xml, paras } = loadDocx(fs.readFileSync(file));
  fs.writeFileSync(file, replaceEntry(zip, DOC_XML, Buffer.from(replaceText(xml, paras[i], paras[i].text.replace(from, to)), 'utf8')));
  fs.writeFileSync(process.env.M1_PERSON_MARK, new Date().toISOString());
}
