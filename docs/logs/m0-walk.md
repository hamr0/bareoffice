# M0 walk: every function, checked in one command

```sh
npm run walk
```

This is the demo, the bench and the hand walk in one script (`examples/walk.js`). It works on a copy of `test/fixtures/fixture.docx` with a throwaway store (a temp `BAREOFFICE_HOME`), so your real `~/.bareoffice` and your documents are never touched. It takes a few seconds, and exits 1 if anything fails.

`npm test` runs the same walk without the speed section (`--no-bench`: timings are noisy on shared CI runners), after the unit tests and their coverage report. `npm run release-check` runs the typecheck, the primitives check and `npm test`, so it has no speed section either: only `npm run walk`, by hand, times it.

## How to read the output

Each step prints what it did, what it expected, what it got, then `✓` or `✗` and the milliseconds it took:

```
4. Tamper: change one word of stored text (14 days -> 90 days), then verify.
   expected: verify fails: "text does not match its hash"
   got:      line 2: text does not match its hash sha256:9fb557323507 (tampered) (ledger restored, verify ✓ again)
   ✓ 7.7 ms
```

A tamper step is a pass when verify catches the damage. The ledger is put back after every tamper, so each step starts clean.

The 16 steps: open, read, edit, verify; tamper a word, the actor; an outside edit to the .docx (caught, then logged as `unknown`); find; cite; checkCite (true, altered, swapped text, and from the saved JSON in a fresh process); a quote that is not in the paragraph (refused, ledger unchanged); broken JSON on line 2 (also breaks the chain at line 3); a swapped quote, both as a changed text and as a forged text with a fitting hash; redact (still ✓, listed as redacted, history shows `null` and then the words after restore); history.

The speed section times each function on a generated 1500-paragraph document (median of 5 runs) against a budget of about 3x what the author's machine measured. Over budget is a `✗`. The last line is `N/N ✓`, or the list of failed steps.

## Try it by hand (optional)

The walk does all of this itself. Do it by hand only to see the ledger with your own eyes. All commands are zsh, run from the repo root, in one terminal (the variables live in it).

```sh
export W=/tmp/bo-walk; rm -rf $W; mkdir -p $W
cp test/fixtures/fixture.docx $W/fixture.docx
export BAREOFFICE_HOME=$W/home D=$W/fixture.docx
export L=$BAREOFFICE_HOME$D.jsonl      # the ledger of that document
node --input-type=module -e "
import * as bo from './src/index.js';
const me = { actor: 'agent:walk' };
const d = bo.open(process.env.D, me);
const [hit] = bo.find(d, 'Paragraph number 3 ');
bo.edit(d, { op: 'replace', chunk: hit.chunk, text: 'Paragraph number 3 now says: payment is due within 14 days.' }, me);
"
node examples/verify.js $D          # ✓
cp $L $W/ledger.good                # restore point
nano $L
```

In nano:

- Ctrl+W searches. Type the search exactly, then Enter. For the actor use `agent:walk`; for a quote use `:"number 7 has"` with the colon and both quotes.
- Ctrl+C shows which line the cursor is on. Alt+W jumps to the next match.
- Ctrl+O, Enter saves; Ctrl+X leaves.
- Change `14` to `90` in line 2 and `node examples/verify.js $D` says `line 2: text does not match its hash ... (tampered)`. Change `agent:walk` to `agent:evil` in line 1 and it says `bad signature` and `chain broken`.
- To redact, delete the words between the quotes but keep the colon: `:"Paragraph number 3 now says: ..."` becomes `:""`. Verify stays ✓ and prints a `redacted:` line.
- Put the good ledger back after each try: `cp $W/ledger.good $L`.

Never open the `.docx` in nano or any text editor: a .docx is a zip, and an editor saves it as text and breaks it. The walk edits the .docx from a script instead.

Clean up: `rm -rf $W; unset W D L BAREOFFICE_HOME`.
