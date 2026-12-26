# Changelog

## [0.2.0] - 2026-12-25

bareoffice now has an MCP server and a `bareoffice` command, and `edit` can
take a list of changes, move paragraphs and write Word tracked changes. It
still has no runtime dependencies.

**Upgrading from 0.1.0, check these:**

- With Track Changes switched on in a document, edits now wait in Word for a
  person to accept or reject them, and some are refused.
- `edit` refuses a document whose log 0.1.0 began if this version reads its
  paragraphs differently.
- `delete` now refuses a paragraph that holds a form piece.
- A document with a raw `<` inside an attribute value can no longer be edited.

The details are under Changed.

### Added

- **`read(doc, from?, to?)`** returns the chunk ID, address and text of every
  paragraph, or of a stretch of them. It writes nothing.
- **`edit` takes a list of edits.** All are checked before any is written, and
  one bad edit changes nothing. Each still gets its own log line. One edit works
  as before.
- **`edit` can move a paragraph:** `{op: 'moveAfter' | 'moveBefore', chunk,
  anchor}`. It keeps its ID, history and look. Plain paragraphs only, standing
  directly in the body; anything else is refused with "move it in Word".
- **Every `open` line carries the version of bareoffice that wrote it**,
  signed. `history` returns it. Older logs stay valid.
- **An MCP server** (`src/mcp/server.js --actor <name> [--folder <path>]`) with
  eight tools named as the library's functions. `edit` takes up to 50 changes
  and answers with what was added or changed; `read` and `history` come in
  pages. `find` answers with a `total`, the number of paragraphs that hold the
  words, and `history` with `counts` per kind (edits, opens, quotes, outside
  changes) next to its `total`. A `history` of a chunk with nothing logged says
  so in a `note`, with the number of events in the whole document's log. A call
  still working after 10 seconds is stopped and refused, with nothing written
  (one that is unzipping then is stopped when the unzip ends). One that has
  begun to write is finished, and `cite` counts as writing from the start, so it
  is not stopped. Open documents stay open.
- **A `bareoffice` command** for the operator: `mcp` (the server), `verify`,
  `history` (every event, then counts per UTC day and actor) and `export` (the
  log and the public key, never the private one, overwriting nothing). `verify
  --from <folder>` checks a document against an export, without the store.
  `verify`, `history` and `export` edit no document.

### Changed

- **With Track Changes switched on in the document, edits are Word tracked
  changes** by `<actor> (bareoffice)`, for a person to accept or reject:
  `replace` marks the changed words, inserts mark the new paragraph, `delete`
  strikes the paragraph out (it stays and reads as empty), moves are refused.
  A paragraph with a change waiting cannot be edited again until then. Some
  inserts and deletes are refused too, such as right before a table or at the
  end of a cell; `bareoffice.context.md` lists them. `edit` is also refused if
  `word/settings.xml` cannot be read. `Doc` has `trackChanges`; the MCP `open`
  and `edit` answers say so.
- **bareoffice's own waiting changes do not block edits of other paragraphs.**
  Anyone else's tracked changes still block every edit, as before.
- **`edit` refuses a document whose log was begun under the older reading** of
  its paragraphs (see Fixed), with nothing written; `verify` reports that the
  root or the paragraph count differs. You can move that document's log out of
  the store (keep it) and `open` the document again to start a new one. `cite`
  is not refused, so do not `cite` on such a log.
- **`delete` refuses a paragraph that holds a form piece** (date picker, check
  box, drop-down, other content control that is more than a wrapper, or an
  old-style form field): remove it in Word. Citation controls and ordinary
  fields do not count.
- **A raw `<` inside an attribute value counts as broken tags.** XML does not
  allow it. Such a document is read and cited, never edited.
- **`replace` makes each separate change on its own.** Unchanged words between
  two changes keep their look, and one `replace` can change the words on both
  sides of a check box, footnote mark or other thing that is not text, as long
  as something unchanged (a space is enough) stays beside it.
- **New text may hold tabs.** `replace`, `insertAfter` and `insertBefore` write
  each as a Word tab, and `replace` can fill a blank beside a tab, such as the
  one after `Name:`. A tab already in a paragraph still cannot be removed or
  moved. Line breaks are still refused.
- **The refusal for a removed or moved tab, line break or non-breaking hyphen
  says what is wrong:** which kind is missing and how many the paragraph and
  the new text have, or that their order does not fit.
- **The write lock is held only while writing.** Edits are checked and worked
  out first, so a long list does not keep other writers out for seconds. If
  someone else writes meanwhile, the edit is refused and nothing is written. An
  edit refused for its content no longer waits for the lock.

### Fixed

- On Windows, a save blocked because another program has the document open for
  a moment is tried again, in place of failing at once: for up to 1 second in
  all for a list. The file is checked again before each new try, and a change
  that program saved meanwhile stops the edit. One saved during the check itself
  can still be overwritten.
- A tab, line break or non-breaking hyphen deleted with Track Changes is no
  longer read as text, nor is a `<w:t>` inside `<w:del>`.
- A `>` inside a quoted attribute value no longer leaks into the text or hides
  a tab, line break or non-breaking hyphen. Tags inside comments, CDATA
  sections and processing instructions are no longer read. Tab stops are no
  longer read as tabs when `<w:pPr>` has a space in it or a comment before it.
- An inserted paragraph carries the namespace declarations of the paragraph
  whose look it copies, so a prefix declared on that paragraph is not left
  undeclared in the new one.
- `history` and `open` on a log line that is JSON but not a ledger line say
  which line it is and to run `verify`, not a `TypeError`.
- A document with a character reference beyond Unicode (`&#x110000;` and up) is
  refused as a bad file with a plain message, not `Invalid code point`.

## [0.1.0] - 2026-12-23

First release. bareoffice is a small library that lets an agent read and edit a
Word file (`.docx`) and keeps a signed record of what it did. It is a
JavaScript library only: there is no command line tool and no MCP server, and
`.docx` is the only format. It needs Node 22.2 or newer and has no runtime
dependencies. Install with `npm install bareoffice`. The npm package carries
TypeScript types; a GitHub install has none.

### Added

- **Read a document as paragraphs.** `open(file, { actor })` turns the body of
  a `.docx` into chunks, one per paragraph. Each chunk has an ID that stays the
  same when other paragraphs are inserted or deleted. `actor` names who is
  acting. The path must be absolute.
- **Find text.** `find(doc, text)` returns the chunks that hold the exact,
  case-sensitive words.
- **Edit in place.** `edit(doc, op, { actor })` can `replace`, `insertAfter`,
  `insertBefore` or `delete` a paragraph. Only `word/document.xml` is
  rewritten, and only where the edit is. Every other part of the file is
  copied byte for byte.
- **A signed record of every open, edit and cite.** Each document has its own
  log, kept in `~/.bareoffice/` (or `BAREOFFICE_HOME`), outside the document.
  Each line is signed with an ed25519 key that bareoffice makes in that folder,
  and linked to the line before it by its hash. The words can be blanked later
  and the log still verifies.
- **Check the record.** `verify(file)` checks every link and signature, and
  that the file on disk matches the last logged state. It writes nothing.
- **Read the record back.** `history(file, chunkId?)` shows who did what and
  when, with the text before and after. It does not check the log; `verify`
  does.
- **Prove a quote.** `cite(doc, chunk, quote, { actor })` returns a proof that
  the exact words are in that paragraph of that version of the document.
  `checkCite(citation)` checks it offline, without the document. It does not
  tell you the document version is real: compare `doc_root` with one you
  trust, such as the one in the log.
- **Changes made outside bareoffice are caught.** If a person or another tool
  changes the file, the next `open` logs each changed paragraph with the actor
  `unknown`.
- **Safe for two processes.** Writes to one document take a short lock, so two
  processes cannot write over each other's log lines.
- **A guide for you or your agent** in `bareoffice.context.md`, and a list of
  the functions in `primitives.json`.

### What it refuses

A refused edit changes neither the file nor the log.

- **Tracked changes** not yet accepted or rejected block every edit. Settle
  them in Word first. Reading and citing still work.
- **Text that is not plain typed text** cannot be replaced: fields (page
  numbers, dates, tables of contents, form boxes), most content controls, and
  other special forms. The words around it can be changed.
- **One `replace` cannot reach across something that is not text**, such as a
  check box, footnote mark, picture, symbol or equation. Change each side on
  its own.
- **Tabs, line breaks and non-breaking hyphens** cannot be written or removed
  by `replace`.
- **Text boxes that Word saved twice** are read but never edited.
- **Paragraphs the document needs** cannot be deleted: the last one in a table
  cell or text box, or one that holds a section break.
- **Macro files** (`.docm`, or any file with macros) are read but never edited.
- **Broken tags** in `word/document.xml`: every edit is refused. An edit that
  would break them is refused too.
- **Large or unusual files** are not opened: over 128 MiB, a
  `word/document.xml` over 64 MiB unpacked, zip64 or encrypted zips.

The full list of refusals is in `bareoffice.context.md`.

### Known limits

- Only the body is read. Headers, footers, footnotes, endnotes and comments are
  not.
- Old-style form check boxes, footnote marks, pictures, symbols and equations
  do not show in the text bareoffice returns. A newer (content control) check
  box does show, as a character such as `☐`, but `replace` cannot change it.
- The record shows tampering; it does not prevent it. Whoever holds the key can
  sign, and the newest lines can be cut off.
- An agent with its own shell can reach the store. Block that on your side.
- It does not check files for malware or hostile content, and text in a
  document may carry instructions aimed at your agent.
