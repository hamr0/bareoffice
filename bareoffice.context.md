# bareoffice - Integration Guide

## What this is

bareoffice is a small headless library for an agent to read and edit a Word document (.docx) and leave a trail it cannot quietly rewrite. A document becomes chunks (paragraphs) with stable IDs. Every open, edit and cite adds one line to a signed, hash-chained ledger kept outside the document. Pure ESM, Node >= 22.2, zero runtime dependencies. An MCP server gives the same eight functions to an agent, and a `bareoffice` command lets the operator check, read and export the logs. docx only.

## What bareoffice is and is not

- It is a reader, an in-place editor, a quote prover and a trail: `open`, `read`, `find`, `edit`, `cite`, `checkCite`, `verify`, `history`.
- It is not an office suite: no formatting tools, no rendering, no xlsx/csv/pptx yet. Edits change the text of a paragraph in place; the rest of the file stays byte-identical.
- It is tamper-evident, not tamper-proof, and not proof against prompt injection (see Threat model).

## Minimal usage

```js
import { open, find, cite, checkCite, edit, verify } from 'bareoffice';

const actor = { actor: 'agent:a' };            // who is acting; never 'unknown'
const doc = open('/home/me/work/report.docx', actor);
const [hit] = find(doc, 'net 30 days');          // { chunk, addr: 'p:12', at: 40 }
const c = cite(doc, hit.chunk, 'net 30 days', actor);
checkCite(c);                                    // true, offline, no document needed
edit(doc, { op: 'replace', chunk: hit.chunk, text: 'Payment is due within 14 days.' }, actor);
verify('/home/me/work/report.docx');             // { ok: true, problems: [] }
```

## Configuration

| Setting | Meaning |
|---|---|
| `BAREOFFICE_HOME` (env) | The store. Absolute path, default `~/.bareoffice`. Holds `key`, `key.pub` and one `<mirrored doc path>.jsonl` ledger per document. Folders 0700, files 0600. |
| `{ actor }` | Required on `open`, `edit`, `cite`. A non-empty string other than `unknown` (reserved for `outside` lines). |

## Public API

The full list, with when to use each, signature, how it fails and an example, is `primitives.json` (generated from the JSDoc in `src/index.js`; `npm run build:primitives`).

- `open(file, { actor })` -> `Doc`. Assigns chunk IDs on first sight, logs an `outside` line if the file changed behind bareoffice's back, then logs `open`.
- `read(doc, from?, to?)` -> `[{ chunk, addr, text }]`. The paragraphs `from` to `to`, counted from 1 like `p:N`, both inclusive; all of them by default. `to` past the end stops at the end, `from` past the end gives `[]`; a `from` or `to` that is not a whole number of at least 1, or `to` before `from`, is refused. Like `find`: refused when the file changed since `open`, writes nothing, not a ledger line.
- `find(doc, text)` -> `[{ chunk, addr, at }]`. Chunks whose text contains `text` (exact, case-sensitive); `at` is the first match's offset in the chunk. Read only: not a ledger line, since `open` already logged the read and `cite` logs what is quoted.
- `edit(doc, ops, { actor })`. `ops` is one op or a list of them. An op is `replace`, `insertAfter`, `insertBefore` (each with `chunk`, `text`), `delete` (`chunk`), or `moveAfter` / `moveBefore` (`chunk`, `anchor`): put paragraph `chunk` right after or before paragraph `anchor`. A moved paragraph keeps its ID, history and look, its XML going over byte for byte: reorder by moving, not by deleting and retyping. Each is logged before the file is written, one ledger line per op; insert and move lines also sign `anchor`, the chunk you pointed at. A list is applied in order, each op seeing the result of the ones before, and all are checked before anything is written: one bad op changes nothing, and the message names it (`edit 3 of 5: ...`).
- `cite(doc, chunk, quote, { actor })` -> `{ doc_root, chunk, chunk_hash, index, size, proof, text, quote }`. Refuses a quote that is not word for word inside the chunk. The ledger line keeps the quote in its `text` part.
- `checkCite(citation)` -> boolean. Offline and never throws: the quote is inside `text`, `text` hashes to `chunk_hash`, and `proof` leads to `doc_root`. It proves the quote is in a document whose root is `doc_root`; comparing that root with one you trust (the one on a ledger line) is your job.
- `verify(file)` -> `{ ok, problems, redacted? }`. Replays the ledger: chain, signatures, roots, and that the file on disk matches (a mismatch reads "changed outside bareoffice", which can also mean an interrupted write: the next `open` logs the file as it now stands as an `outside` line by `unknown`, so the interrupted edit does not land). Does not throw on a damaged document; it throws `ledger is busy` if another process holds the write lock for over 2 s. Writes nothing.
- `history(file, chunkId?)` -> the timeline with before/after texts (null when redacted); a cite event also has `quote`, null unless it matches the signed `quote_hash`; insert and move events also have `anchor`, the chunk ID the caller pointed at; a move has two changes for the same chunk, at its old address and at its new one; an `open` event has `version`, the bareoffice that wrote it (older logs have none). It throws for a line that is not valid JSON or is malformed: run `verify`.

## MCP server

`node node_modules/bareoffice/src/mcp/server.js --actor <name> [--folder <path>]`, newline-delimited JSON-RPC over stdio. Start-up is refused (stderr, exit 2) with no actor or one the library would refuse, a `--folder` that is not an existing directory given by absolute path, or an unknown or repeated argument. It ends when stdin closes, or on SIGTERM or SIGINT. On a signal the call in hand is finished and answered, and calls still waiting are refused unrun; when stdin closes, every call already sent is run first.

Eight tools with the library's names. No tool takes an actor, and an unknown argument is refused. `file` is an absolute path; with `--folder` it must resolve inside that folder. `read`, `find`, `edit` and `cite` need a file `open`ed in this server.

| Tool | Arguments | Answer |
|---|---|---|
| `open` | `file` | `paragraphs` (count), `readOnly`, `outline` (at most 100: `chunk`, `addr`, `starts`), `note` when there are more, `loggedAs`; with Track Changes on also `trackChanges: true`, and `note` says edits wait for a person in Word |
| `read` | `file`, `from?`, `to?` | `total`, `paragraphs` (`chunk`, `addr`, `text`), `next?` |
| `find` | `file`, `text` | `total` (the number of paragraphs that contain `text`), `hits` (as `find`) |
| `edit` | `file`, `edits` (1 to 50 of `op`, `chunk`, `text?`, `anchor?`) | `written` (count), `changed` (every added, changed or moved paragraph that still exists, in document order: `chunk`, `addr`, `starts`), `loggedAs`; with Track Changes on a deleted paragraph is there too, `starts` empty and `struckOut: true`, and `note` says the edits wait for a person in Word |
| `cite` | `file`, `chunk`, `quote` | the citation |
| `checkCite` | `citation` | `ok` |
| `verify` | `file` | as `verify` |
| `history` | `file`, `chunk?`, `from?` | `total` (events), `counts` (how many of each kind, all four always: `edits`, `opens`, `quotes`, `outsideChanges`; over the whole log or chunk, not the page), `events`, `next?`; `from` is the place in the list, counted from 1; `note` when a `chunk` has no events, with the count for the whole document |

`read` and `history` come in pages of about 12,000 characters of document text (a longer single item comes whole): call again with `from` set to `next`. A refusal is a tool result with `isError` and the library's message, cut at 2000 characters; a fault in the server is the JSON-RPC error `-32603`.

**One call at a time, 10 seconds each.** Tool calls run in the order they came, in a worker thread; `ping`, `initialize`, `tools/list` and argument errors are answered at once. A call still working 10 seconds after it started (time spent waiting for its turn does not count) is stopped and refused: `stopped after 10 seconds: nothing was written. Try fewer edits in a call; if it is still stopped, this file is too slow to handle here`. A call that has begun to write is never stopped: it is waited for, however long, and gives its real answer. `cite` takes the write lock before it reads the file, so it counts as writing from then on and is not stopped. A call that is unzipping when the limit passes is stopped as soon as that unzip ends. Documents stay open across a stop. A worker that dies (out of memory, a fault) answers its call with `-32603` and is replaced; if that call had begun to write, the next one says to open the file again. On Node 24, running out of memory can end the whole server instead: start it again and open the file again. The limit is not an option, and the library itself has none.

## Command line (for the operator)

`bareoffice <command>`, installed with the package (`node_modules/.bin/bareoffice`). It edits nothing, and it is not for agents: they use the MCP server or the library. Paths may be relative to the current directory; they go through the same path guard as the library's.

| Command | What it does |
|---|---|
| `bareoffice mcp --actor <name> [--folder <path>]` | Starts the MCP server above, with the same arguments (`--folder` stays absolute). |
| `bareoffice verify <file>` | `verify`, printed: `ok` or each problem, then the blanked texts, which are not a problem. |
| `bareoffice verify <file> --from <folder>` | The same check against an exported copy: `<folder>/<file name>.jsonl` and `<folder>/key.pub`. |
| `bareoffice history <file>` | Every event (seq, time, actor, op, address, words before and after, the quote of a cite), then counts per UTC day and actor: `2026-12-24  agent:a: 60 edits, 1 open`. An open line also shows the version that wrote it. Edits (`replace`, `insertAfter`, `insertBefore`, `delete`, `moveAfter`, `moveBefore`) are counted apart from opens, quotes and outside changes; one edit is one paragraph changed by one op. |
| `bareoffice export <file> <folder>` | Copies the ledger (mode 0600) and `key.pub` into the folder, making it if needed. |

- **Exit codes:** 0 done and fine; 1 `verify` found a problem (a missing log is one); 2 the command could not run (bad arguments, a refused path, for `history` and `export` a missing log). `history` runs `verify` too: when that finds a problem (a document changed outside bareoffice is one) it still lists the log, warns on stderr and exits 0; a log it cannot read at all exits 2 with what `verify` finds.
- **Output is safe to print:** control, format and line-separator characters from documents, logs and paths are shown as codes such as `\u{1b}`, tabs and newlines in document text too.

### Verify an export

```sh
bareoffice export report.docx handover/          # on the operator's machine; prints key: sha256:...
bareoffice verify report.docx --from handover/   # anywhere, with the document; no store is read or made
```

- `export` overwrites nothing: a ledger already in the folder is refused, and so is a different `key.pub`, with nothing written. Several documents signed by the same key can share a folder. It never copies the private key or the document, but the log holds the document's words.
- The log is looked up by the document's file name, so keep the name. The path on the log's first line is printed, not compared.
- Whoever swaps the ledger and `key.pub` together can forge an export. Compare the fingerprint `verify --from` prints (SHA-256 of the key's DER) with the one the operator gives you by another route.

## Architecture

One ledger per document. Each line has a `signed` part (seq, prev hash, time, actor, op, changes, roots, file hash, plus `quote_hash` on cite lines, `anchor` on insert and move lines and `version` on open lines; chained and ed25519-signed) and a `text` part (the words, keyed by their hash, not signed). Blanking a text entry is redaction and still verifies; changing one is tampering. The document root is an RFC 6962 Merkle root over `(chunk ID, text hash)` leaves, so it covers the IDs too.

## What's NOT in bareoffice, and why

- No editing from the command line. An agent that could run it could name itself on every call.
- No xlsx, csv or pptx (later modules).
- No guard against an agent's own shell: the path guard covers bareoffice's tools only. The operator must deny `~/.bareoffice/` to the agent's other tools.

## Threat model summary

- Guaranteed: an edit, read or quote that went through bareoffice is in a signed chain; deleting or reordering a middle line, or changing a signed field, is caught by `verify`; a change made outside bareoffice is logged on the next `open` as `outside`, actor `unknown`.
- Not guaranteed: the newest lines can be cut until a later stamp; whoever holds the key can sign; document text is untrusted data and may carry instructions aimed at the agent. Acting on it is the agent's responsibility.
- Not a file vetter: bareoffice never damages a file and never lies in the log, but it does not check for malware or hostile content. Whoever hands the file over does that first (for example with ClamAV). A rigged file can make a read slow (the MCP server stops it after 10 seconds; the library does not).
- Not guaranteed: what an agent tells its user. Asked to sign as someone else, an agent may type that name into the document and say it signed; the log still has the name set at start-up. Trust `history`, not the message or words in the document.

## Gotchas

- A list of edits is all-or-nothing for refusals, not for failures while writing. If another program changes the file, a write fails or the process dies part way, the first edits stay written (the error says how many) and the ledger is at most one line ahead of the file: `open` again.
- In one list, two `insertAfter` on the same chunk, or two `moveAfter` on the same anchor, land in reverse order (each goes right after it), and an op cannot point at a paragraph inserted earlier in the same list: its ID is not known yet.
- Only the body (`word/document.xml`) is read: headers, footers, footnotes, endnotes and comments are not, so `find` never sees them, and an outside change to one logs an `outside` line that lists no changed paragraph.
- A handle goes stale: after any outside change (or `file changed since open`), call `open` again.
- `find` and `cite` read the file; a quote must match exactly, including case and spacing.
- `cite` returns the full chunk text with the proof, so a citation is as private as the paragraph it carries.
- Macro-enabled files (.docm, VBA parts) are readable, never edited.
- Files over 128 MiB are refused. So is a document.xml with an unclosed `<w:t>` (`open` throws `unclosed <w:t>`), and one with a character reference beyond Unicode, such as `&#x110000;` (`bad character reference in word/document.xml`).
- A ledger does not carry across a change in how paragraphs are read, one made by the published 0.1.0 included. Read differently since 0.1.0: a tab, line break or non-breaking hyphen deleted with Track Changes used to be read (and so was a `<w:t>` inside `<w:del>`); a `>` inside a quoted attribute value of a `<w:t>` used to leak into the text, and one on a tab, line break or non-breaking hyphen used to hide it; tags inside comments, CDATA sections and processing instructions used to be read; and tab stops used to be read as tabs when `<w:pPr>` had a space in it or a comment before it. Changed before 0.1.0: a table inside a text box used to count as the outer paragraph's text, and text moved away with Track Changes used to be read where it had been. `verify` then reports `root recomputed from the file differs from last logged root_after`, or `file has N paragraphs, the ledger has M` when the number of paragraphs changed, and every edit is refused, with nothing written (a change made outside bareoffice ends this: the next `open` logs it as `outside`, and the log matches again). That `outside` line, by `unknown`, also lists the paragraphs now read differently as changed or removed, though nobody edited those words. Move that document's ledger out of the store and `open` it again to start a new one. Do not `cite` on such a ledger either: `cite` is not refused and adds a line, and for a paragraph that is now read differently `checkCite` returns false and, if the quote is only part of the paragraph, `verify` adds `cite text holds words that are not the signed quote_hash (swapped quote)`. From this cause, that is not tampering.
- Only the text a person would call current is read: deleted text and text moved away with Track Changes are not, whatever they hold.
- A tab is read as a tab, a line break as a newline and a non-breaking hyphen as `-`. Legacy form check boxes, footnote and endnote marks, pictures, symbols (`w:sym`), soft hyphens and equations are not in the text bareoffice returns, so an agent cannot see where they sit: a form line reads ` Yes  No`, with no sign of its boxes. A content-control check box is different: its box character (such as `☐`) is read as text, but `replace` cannot change it.
- Tracked changes not yet accepted or rejected block every edit, unless they are bareoffice's own: settle them in Word first. `open`, `find`, `cite`, `verify` and `history` still work.
- **Track Changes.** When the document has it switched on (`w:trackRevisions` in `word/settings.xml`; `doc.trackChanges`, read at `open`), edits are written as Word tracked changes, by `<actor> (bareoffice)`, and wait until a person accepts or rejects them in Word. There is no option and nothing changes the switch.
  - `replace` marks the changed words; `insertAfter` and `insertBefore` mark the new paragraph as added; `delete` strikes the paragraph out, which stays in the file and reads as empty (its ledger line is `delete`, from its words to none). `moveAfter` and `moveBefore` are refused: move it in Word.
  - A paragraph with a change waiting cannot be replaced, deleted or moved until a person has settled it; the others can, and it can be the anchor of an insert. After an insert behind the last paragraph of the document, that old last paragraph waits too: Word ties the two by its paragraph mark.
  - Refused because Word's own marks are not proven there: an insert or delete that no paragraph follows in the same body, cell or box (before a table, at the end of a cell or box; only an insert after the last paragraph of the body is made), delete of the last paragraph of the body, and delete of a paragraph holding more than typed text, tabs, breaks, links and bookmarks.
  - A mark counts as bareoffice's by its author name ending in ` (bareoffice)`; anyone can type that name, and all it gets them is that the other paragraphs stay open.
  - On the next `open` after a person accepted or rejected, the change is logged like any made in Word (`outside`, by `unknown`). The log does not say "accepted" or "rejected". After accepted replaces and inserts no words changed, so the line lists none. Paragraphs are matched by their words, so rejecting an insert and a delete that sit side by side can give the restored paragraph the added one's chunk ID, and of two empty paragraphs side by side either ID may be the one that stays.
  - Switched off again with changes still open, the waiting paragraphs still wait and the others are edited without marks.
- `replace` takes the paragraph's whole new text and works out the separate changes itself, comparing word by word (Chinese, Japanese and Thai: character by character). Each change is checked on its own, and either all are made or none. A word that is in both texts stays where it was, in its own look, however small (a `the` that survives a rewritten sentence keeps its bold); new words take the look of the run where their change starts, and words added right where a run starts join that run. In repeated text, where a removal or an insertion could sit in several places, a place that is allowed is chosen. A paragraph of more than about 6000 words may be compared as one change from the first difference to the last: the words between then take the look of the first, or the edit is refused.
- `replace` changes plain typed text only. Text that Word fills in or keeps in a special form is refused: a field (page number, date, table of contents, form box), a content control that is more than a wrapper (data binding, dropdown, date, checkbox, lock, gallery, placeholder, or anything unknown), a symbol or emoji saved twice, ruby, and any construct bareoffice does not know. The words around it can be changed, on both sides in one `replace`, but no single change may reach across it: leave a space or an unchanged word between the two new pieces and it. At the end of a paragraph that ends in such a piece there is no plain place for new words, so that is refused too.
- `replace` never reaches across something that is not text (a check box, footnote mark, picture, symbol, equation, or any element not known to be harmless; comments and bookmarks are harmless): the message says `something that is not text ... sits there`. One `replace` can change the words on both sides if something unchanged (a space is enough) stays beside it; `cat` and ` sat` around a footnote mark can become `dog stood`, not `dogstood`. New words added exactly where such a thing sits, between typed text on both sides (`cat` to `cats` before a footnote mark), are refused too: nobody can tell which side is meant. Words appended to a paragraph that ends in such a thing are written before it, so a trailing footnote mark moves to the end of the new words.
- `replace` cannot remove or move a tab, line break or non-breaking hyphen that is already there, and cannot write a line break: the new text must keep them, in order. The refusal says which kind is missing, with the count in the paragraph and in the new text, or that the order does not fit. New text may hold tabs, in `replace`, `insertAfter` and `insertBefore`: each extra one is written as a Word tab (`<w:tab/>`) in the run that takes the words. Where the new text has more tabs than the paragraph, the old ones are taken to be those that leave the most words on the same side of each, and on a tie the earliest (in a very long paragraph, past about 6000 words and tabs, simply the earliest). The words around them can change freely, and so can move from one side to the other. New words can go where there is no typed text yet (the blank after `Name:` and a tab, before a leading tab, between two tabs, beside a line break): they are written directly beside it, in the look of the run that holds it (after the one before the spot, if there is one). Where typed text starts or ends right at the spot, they join that text's run instead. Between two tabs with a check box or other such thing there, the edit is refused.
- `insertAfter`, `insertBefore` and `delete` are refused inside a field that spans paragraphs (such as a table of contents) or inside such a content control, and `delete` also for a paragraph that holds only part of a field.
- A paragraph that holds a text box refuses `replace` and `delete` (`insertBefore` and `insertAfter` work; `insertAfter` lands after the box), and that includes a text box holding a table: the paragraph's text is only the text outside the box, and each paragraph inside the box is its own chunk.
- Word can save one text box twice (a new form and an old one, inside `<mc:AlternateContent>`). Each copy is its own chunk, so `find` returns both, and `cite` works on either. Every edit on either copy is refused (`replace`, `insertAfter`, `insertBefore`, `delete`): changing one would make apps show different words, so change it in Word.
- Word can also save a few words or a symbol twice inside one paragraph (an emoji, for example). The paragraph's text then holds what every copy says (`Total 10Total 10`, or `😊` kept as text in one copy only). `replace` may change the other words, never these; `delete` (both copies go), inserts, `find` and `cite` work.
- `moveAfter` and `moveBefore` take plain paragraphs only. The paragraph and the anchor must both stand directly in the body: not in a table, text box or content control. The paragraph may hold typed text and its look, tabs, line breaks (page breaks too), non-breaking hyphens, links, and bookmarks that begin and end in it (and Word's own spelling and page marks). Anything else is refused by element name, ending `move it in Word`: form pieces, fields, pictures, footnotes, comments, text boxes, section breaks, symbols, and whatever bareoffice does not know. So are a move out of or into a field that spans paragraphs, a move of the only paragraph between two tables (Word would show them as one) or of the last paragraph after a table, and a move to where the paragraph already is (two identical paragraphs next to each other cannot be swapped: the file would not change). A refusal does not hold a line in its place: the plain paragraphs around it can still be moved, and the log names those.
- Only bareoffice's own moves are logged as moves. A paragraph moved in Word, or a move whose file write was interrupted, shows on the next `open` as an `outside` change, where the paragraph that moved may get a new ID.
- `delete` is refused for the last paragraph in a table cell or a text box, and for a paragraph that holds a section break. It is not refused for the only paragraph between two tables: they then touch, and Word may show them as one.
- `delete` is also refused for a paragraph that holds a form piece: a content control that is more than a wrapper (date picker, check box, drop-down, plain-text box, anything unknown, empty ones too) or an old-style form field, in a text box inside the paragraph too. Remove such a paragraph in Word. A citation control and ordinary fields (page number, cross-reference, link) do not count.
- `insertAfter` and `insertBefore` copy the neighbour's paragraph look (style, alignment, numbering and so on), but no section break. With Track Changes off, the inserted paragraph is not recorded as a Word tracked change: the record of it is the ledger.
- Every edit is refused unless the tags of the new `word/document.xml` are sound: they pair up and nest, every attribute is written `name="value"`, and no tag has the same attribute name twice (names as written; namespaces are not resolved). A document that already breaks this can be read and cited, but every edit on it is refused: `word/document.xml already has broken tags`, or `broken markup in word/document.xml` for markup with no end (a stray `<`, an unclosed comment) and for a raw `<` in an attribute value. This checks tags and attribute names only; it is not XML validation.
- Two processes on one document: each write takes a short lock (`<ledger>.lock`, in the store). `edit` checks and works out the whole list first and takes the lock only to write it; what it read is checked again under the lock before each line, so a list another writer overtook is refused with nothing written. A second writer waits up to 2 s, then throws `ledger is busy`; a writer whose handle is behind the other's edit throws `ledger moved on`: open again. `open` takes the same lock for its reads. `verify` takes no lock and writes nothing (it works on a read-only store): it waits until no lock exists, reads, and re-checks, so it never sees a write half done; it too throws `ledger is busy` after 2 s. The error names the lock file: delete it only if no bareoffice process is running. A lock whose process is dead (or is our own) is taken over; one whose process is alive never is, however long it is held. A lock left empty by a process killed while making it is refused as busy until it is 30 seconds old. On Windows another program that has the document open (a reader, a virus scanner) can block the save for a moment: `edit` tries it again, holding the lock, for up to 1 second in all for a list (counted from the first refused save), and only then fails. The file is checked again before each new try, and a change that program saved meanwhile stops the edit; if the file cannot be read for that check, the edit stops too. On every system, a change saved after the last check has read the file and before the save lands is not seen and is overwritten. Before the first try that gap holds the check, the log line and the writing of the new file: a few milliseconds for a normal document, up to a second or more for one of 100 MB.

## Constraints

- Node >= 22.2, ESM, no runtime dependencies.
- The path of a document must be absolute and must not resolve inside the store. The store check is case-sensitive: on macOS and Windows disks a path in different letter case gets past it.
