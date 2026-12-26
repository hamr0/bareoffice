// Part A, A3: "a person" saves a change to another paragraph, without bareoffice. Loaded with --import, like killhook.mjs: right
// after the first rename onto the document at M1_PERSON_FILE, so after the agent's first write and before its second, whether
// the two are one call or two. The person's own write is not a rename.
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

let done = false;
const rename = fs.renameSync;
fs.renameSync = (from, to) => {
  rename(from, to);
  if (done || to !== process.env.M1_PERSON_FILE) return;
  done = true;
  afterWrite(to);
};
