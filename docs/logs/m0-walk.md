# M0 hand walk: every function, checked by hand (2026-12-12)

About 10 minutes, on branch `m0-build` (`2de3c77` or later). It uses a throwaway store (`BAREOFFICE_HOME`), so your real `~/.bareoffice` is never touched, and a copy of the test fixture, so no document of yours is touched either. All commands are zsh, run from the repo root.

I ran every step headless on 2026-12-12 and pasted what I got under each one. Where a step says "nano", I ran the same change with `sed` instead; only you can check the nano keystrokes and how the terminal looks. Those are listed at the end.

## Setup

```sh
export W=/tmp/bo-walk; rm -rf $W; mkdir -p $W
cp test/fixtures/fixture.docx $W/fixture.docx
export BAREOFFICE_HOME=$W/home D=$W/fixture.docx
export L=$BAREOFFICE_HOME$D.jsonl      # the ledger of that document
echo $L
```

Expected: `/tmp/bo-walk/home/tmp/bo-walk/fixture.docx.jsonl` (the store mirrors the document's path).

Keep the same terminal for the whole walk: the variables `W`, `D`, `L` and `BAREOFFICE_HOME` live in it.

## 1. Run the demo

```sh
npm run demo
```

This runs `examples/demo.js` on its own copy in its own store; it does not use the variables above. It walks the seven functions in 12 steps and exits 1 if any step misbehaves.

Expected: 12 numbered steps, every check line starting with `✓`, no `✗`, and the last lines `✓ all steps behaved as expected` plus a path to look in. The check lines I got (paths and the other detail lines left out; the temp folder name differs on every run):

```
1. Open the document (a copy of yours). bareoffice gives every paragraph an ID and starts its ledger.
   ✓ ledger created: /tmp/bareoffice-demo-XXXXXX/home/tmp/bareoffice-demo-XXXXXX/fixture.docx.jsonl
2. Change one paragraph.
   ✓ ledger line 1: who=agent:demo  op=replace  paragraph=p:2 (p6e593cbb)
3. Verify: is the ledger intact and does it match the document?
   ✓ verify: the ledger is intact and matches the document
4. Tamper: flip one character in an older ledger line (its timestamp), then verify.
   ✓ verify catches it:
   ✓ restored the ledger; verify passes again
5. Change the document behind bareoffice's back (rewrite one paragraph directly inside the .docx), then open again.
   ✓ verify notices the document changed outside bareoffice
   ✓ logged as op=outside, actor=unknown, paragraph=p:3
   ✓ verify passes again: the change is now on the record
6. Redact: blank the stored text of the edit from step 2 (the ledger keeps only its hash).
   ✓ verify: the ledger is intact and matches the document
   ✓ exactly one text is listed as redacted
7. Find a phrase. The document may have changed since step 1, so open it again first.
   ✓ found "Paragraph number 1 has" in 1 paragraph(s): p:2 (p6e593cbb)
   ✓ a phrase that is not there finds nothing
8. Cite a word-for-word quote. This logs a line and returns a proof you can hand to someone else.
   ✓ ledger line 5: op=cite, the quote's hash is signed
9. Check the citation offline: only the citation itself, no document, no ledger.
   ✓ checkCite says true for the real citation
   ✓ checkCite says false for an altered quote
   ✓ checkCite says false when the paragraph text is swapped too
10. Cite something that is not in that paragraph: it must be refused, and nothing is logged.
   ✓ refused: "quote is not in that chunk"; the ledger is unchanged
11. Swap the stored quote in the ledger for other words (the quote is signed), then verify.
   ✓ verify catches the swapped quote:
   ✓ restored the ledger; verify passes again
12. History: who did what, with the words before and after.
   ✓ the edit shows its text before and after
   ✓ the outside change shows up, actor unknown, with its new text
   ✓ the cite shows its quote: "Paragraph number 1 has"
   ✓ history of one paragraph lists only that paragraph
✓ all steps behaved as expected
```

Exit code 0 (`echo $?`).

## 2. Open and edit with a one-liner

```sh
node --input-type=module -e "
import * as bo from './src/index.js';
const me = { actor: 'agent:walk' };
const d = bo.open(process.env.D, me);
const [hit] = bo.find(d, 'Paragraph number 3 ');
bo.edit(d, { op: 'replace', chunk: hit.chunk, text: 'Paragraph number 3 now says: payment is due within 14 days.' }, me);
console.log(d.ids.length + ' chunks; edited ' + hit.addr);
"
```

Expected: `36 chunks; edited p:4`

I got:
```
36 chunks; edited p:4
```

## 3. Verify passes

```sh
node examples/verify.js $D
```

Expected: `   ✓ verify: the ledger is intact and matches the document`, exit 0. Then `wc -l < $L` should print `2` (the `open` line and the `replace` line).

I got:
```
   ✓ verify: the ledger is intact and matches the document
```
and `lines: 2`.

Keep a good copy to restore from after each tamper step: `cp $L $W/ledger.good`

## 4. Tamper with a word of text (nano)

```sh
nano $L
```

Press Ctrl+W, type `within 14 days`, Enter: the cursor lands in line 2 (a long line, nano wraps or scrolls it). Change `14` to `90`. Ctrl+O, Enter to save, Ctrl+X to leave. Then:

```sh
node examples/verify.js $D
```

Expected (exit 1; the hash is the fingerprint of the original words, so it is the same on your machine):
```
   ✗ verify failed
      problem: line 2: text does not match its hash sha256:9fb557323507 (tampered)
```

I got (with `sed -i 's/within 14 days/within 90 days/' $L` in place of nano):
```
   ✗ verify failed
      problem: line 2: text does not match its hash sha256:9fb557323507 (tampered)
```

Restore: `cp $W/ledger.good $L`, and `node examples/verify.js $D` is ✓ again.

## 5. Tamper with the actor (nano)

```sh
nano $L
```

Ctrl+W, `agent:walk`, Enter: the first hit is line 1 (`"actor":"agent:walk"`). Change it to `agent:evil`, save, leave. Then `node examples/verify.js $D`.

Expected (exit 1): line 1 has a bad signature, and line 2 no longer chains to it:
```
   ✗ verify failed
      problem: line 1: bad signature
      problem: line 2: prev hash does not match the line before (chain broken)

   ✓ verify: the ledger is intact and matches the document
```

I got exactly that (with `sed -i '1s/agent:walk/agent:evil/' $L` in place of nano). After `cp $W/ledger.good $L`, verify was ✓ again.

## 6. An outside edit (a script, NOT nano)

Do not open the `.docx` in nano or any text editor: a `.docx` is a zip, and an editor saves it as text and breaks it. This script rewrites one paragraph inside the zip, the way another program would:

```sh
node --input-type=module -e "
import fs from 'node:fs';
import { readZip, entryData, replaceEntry } from './src/zip.js';
import { DOC_XML, paragraphs, replaceText } from './src/docx.js';
const f = process.env.D;
const z = readZip(fs.readFileSync(f));
const xml = entryData(z.entries.find((e) => e.name === DOC_XML)).toString('utf8');
const p = paragraphs(xml).find((q) => q.text.startsWith('Paragraph number 7 '));
fs.writeFileSync(f, replaceEntry(z, DOC_XML, Buffer.from(replaceText(xml, p, p.text + ' (changed by someone else)'))));
console.log('rewrote: ' + p.text + ' (changed by someone else)');
"
node examples/verify.js $D
```

Expected: the rewrite line, then verify fails (exit 1) because the file no longer matches the ledger. Now open again and look at what was logged:

```sh
node --input-type=module -e "
import * as bo from './src/index.js';
bo.open(process.env.D, { actor: 'agent:walk' });
const e = bo.history(process.env.D).find((x) => x.op === 'outside');
console.log(e.op + ' by ' + e.actor + ': ' + e.changes[0].addr + ' -> ' + e.changes[0].after_text);
"
node examples/verify.js $D
```

Expected: `outside by unknown: p:8 -> ...(changed by someone else)`, then verify ✓ again: the change is now on the record.

I got:
```
rewrote: Paragraph number 7 has its own distinct words alpha7 beta7 gamma7. (changed by someone else)

   ✗ verify failed
      problem: file on disk differs from last logged state (changed outside bareoffice)
      problem: root recomputed from the file differs from last logged root_after

outside by unknown: p:8 -> Paragraph number 7 has its own distinct words alpha7 beta7 gamma7. (changed by someone else)
   ✓ verify: the ledger is intact and matches the document
```

Keep this state: `cp $L $W/ledger.good`

## 7. Find, cite, check the citation

```sh
node --input-type=module -e "
import fs from 'node:fs';
import * as bo from './src/index.js';
const me = { actor: 'agent:walk' };
const d = bo.open(process.env.D, me);
const hits = bo.find(d, 'number 7 has');
console.log('find: ' + hits.length + ' hit at ' + hits[0].addr);
const c = bo.cite(d, hits[0].chunk, 'number 7 has', me);
fs.writeFileSync(process.env.W + '/cite.json', JSON.stringify(c));
console.log('cite quote: ' + c.quote);
console.log('checkCite: ' + bo.checkCite(c));
console.log('checkCite with an altered quote: ' + bo.checkCite({ ...c, quote: 'number 8 has' }));
"
node --input-type=module -e "
import fs from 'node:fs';
import * as bo from './src/index.js';
console.log('checkCite from the saved file alone: ' + bo.checkCite(JSON.parse(fs.readFileSync(process.env.W + '/cite.json', 'utf8'))));
"
node examples/verify.js $D
```

Expected: one hit at `p:8`; `checkCite: true`; the altered quote gives `false`; the second script (no document, no ledger, a fresh process) says `true`; verify ✓.

I got:
```
find: 1 hit at p:8
cite quote: number 7 has
checkCite: true
checkCite with an altered quote: false

checkCite from the saved file alone: true
   ✓ verify: the ledger is intact and matches the document
```

Keep this state: `cp $L $W/ledger.good`

## 8. Swap the quote (nano)

The words you quoted are signed. Change them in the ledger:

```sh
nano $L
```

Ctrl+W, type `:"number 7 has"` (with the colon and both quotes), Enter: one hit, in the last line (line 6). Change it to `:"number 8 has"`, save, leave. Then `node examples/verify.js $D`.

Expected (exit 1): a problem on line 6.

I got (with `sed -i 's/:"number 7 has"/:"number 8 has"/' $L` in place of nano; `grep -o ':"number 7 has"' $L | wc -l` gave `1`, so there is exactly one place to change):
```
   ✗ verify failed
      problem: line 6: text does not match its hash sha256:ab051335eb9c (tampered)

   ✓ verify: the ledger is intact and matches the document
```

Restore with `cp $W/ledger.good $L`: verify is ✓ again.

## 9. Redact a text: still ✓

Redaction is blanking the words, keeping the hash. Blank the text of the edit from step 2:

```sh
nano $L
```

Ctrl+W, `now says`, Enter: line 2. Delete the words between the quotes after the colon, so that `:"Paragraph number 3 now says: payment is due within 14 days."` becomes `:""`. Save, leave, `node examples/verify.js $D`.

Expected (exit 0): ✓ and a `redacted:` line naming line 2.

I got (with `sed` in place of nano):
```
   ✓ verify: the ledger is intact and matches the document
      redacted: line 2, text for sha256:9fb557323507… is blank or removed (allowed, not tampering)
```

## 10. History

```sh
HIST="
import * as bo from './src/index.js';
for (const e of bo.history(process.env.D)) {
  const c = e.changes[0];
  const what = e.op === 'replace' || e.op === 'outside' ? ': ' + JSON.stringify(c.before_text) + ' -> ' + JSON.stringify(c.after_text) : e.op === 'cite' ? ': quote ' + JSON.stringify(e.quote) : '';
  console.log(e.seq + ' ' + e.actor + ' ' + e.op + (c ? ' ' + c.addr : '') + what);
}
"
node --input-type=module -e "$HIST"
```

Expected, with the redaction from step 9 still in place: six lines; the `replace` line has its after text as `null` (redacted), the `outside` line shows before and after, the `cite` line shows the quote. Then `cp $W/ledger.good $L` and run the last command again: the `replace` line now shows its words.

I got (redacted, then restored):
```
0 agent:walk open
1 agent:walk replace p:4: "Paragraph number 3 has its own distinct words alpha3 beta3 gamma3." -> null
2 unknown outside p:8: "Paragraph number 7 has its own distinct words alpha7 beta7 gamma7." -> "Paragraph number 7 has its own distinct words alpha7 beta7 gamma7. (changed by someone else)"
3 agent:walk open
4 agent:walk open
5 agent:walk cite p:8: quote "number 7 has"

(restored)
0 agent:walk open
1 agent:walk replace p:4: "Paragraph number 3 has its own distinct words alpha3 beta3 gamma3." -> "Paragraph number 3 now says: payment is due within 14 days."
2 unknown outside p:8: "Paragraph number 7 has its own distinct words alpha7 beta7 gamma7." -> "Paragraph number 7 has its own distinct words alpha7 beta7 gamma7. (changed by someone else)"
3 agent:walk open
4 agent:walk open
5 agent:walk cite p:8: quote "number 7 has"
```

## Clean up

```sh
rm -rf $W; unset W D L BAREOFFICE_HOME HIST
```

## What only you can check

- The nano keystrokes in steps 4, 5, 8 and 9 (Ctrl+W search terms land where this page says, and saving keeps the line as one line). I used `sed` for the same edit.
- That pasting the multi-line `node --input-type=module -e "..."` blocks into your own zsh works (I ran them from a zsh script, not typed into an interactive prompt).
- How the output looks in your terminal (the `✓`/`✗` marks and the indentation).
