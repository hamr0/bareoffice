```
                    ╭──────────────────────────────────────────╮
                    │  ╔╗ ╔═╗╦═╗╔═╗╔═╗╔═╗╔═╗╦╔═╗╔═╗            │
                    │  ╠╩╗╠═╣╠╦╝╠╣ ║ ║╠╣ ╠╣ ║║  ╠╣             │
                    │  ╚═╝╩ ╩╩╚═╚═╝╚═╝╚  ╚  ╩╚═╝╚═╝            │
                    │    read ──→ edit ──→ prove               │
                    │      ↑                  │                │
                    │      └──────────────────┘                │
                    ╰──╮───────────────────────────────────────╯
                       ╰── office files for agents, every change on record
```

<p align="center">
  <img src="https://img.shields.io/badge/license-Apache%202.0-2a4f8c" alt="license: Apache 2.0">
  <img src="https://img.shields.io/badge/deps-zero-2a4f8c" alt="zero runtime dependencies">
</p>

**Give an agent hands for office files. Every change is on record.**

Agents read and edit documents all day, and today that means a full office suite or a one-off script. Neither one leaves a trail you can trust. bareoffice is a small headless library that reads Word files (.docx) and makes content edits in them. Every change is recorded before → after, per paragraph, in a signed, hash-chained log.

No UI and no formatting tools. The frontier labs already do that well. This is the missing piece underneath: easy office access for agents, traced every time. Use it as a JavaScript library, or give an agent that speaks MCP its server.

## Quickstart

Needs Node 22.2 or newer. The npm package carries TypeScript types; a GitHub install has none.

```sh
npm install bareoffice
```

```js
import { open, find, edit, verify } from 'bareoffice';

const me = { actor: 'agent:a' };                         // who is acting; goes on every log line
const doc = open('/home/me/report.docx', me);            // absolute path
const [hit] = find(doc, 'net 30 days');                  // the paragraph that holds the text
edit(doc, { op: 'replace', chunk: hit.chunk, text: 'Payment is due within 14 days.' }, me);
console.log(verify('/home/me/report.docx'));             // { ok: true, problems: [] }
```

The full contract, for you or your agent, is in [bareoffice.context.md](bareoffice.context.md).

## Use it from an agent (MCP)

Install it (`npm install bareoffice`), then add the server to your client's MCP config, with absolute paths:

```json
{
  "mcpServers": {
    "bareoffice": {
      "command": "/home/me/app/node_modules/.bin/bareoffice",
      "args": ["mcp", "--actor", "my-agent"]
    }
  }
}
```

- `--actor <name>` is required. It is the name on every log line; the agent cannot choose or change it.
- `--folder <path>` (optional, absolute) limits the server to files inside that folder, links followed. Without it the server may open any `.docx` your user can.
- The agent gets eight tools: `open`, `read`, `find`, `edit`, `cite`, `checkCite`, `verify`, `history`. It passes the absolute path of the file.
- An agent with its own shell can reach the log and the signing key. Block `~/.bareoffice/` for its other tools, or run the server as another OS user.

On Windows, use `"command": "node"` with `.../node_modules/bareoffice/src/cli.js` as the first argument.

## Check the log yourself

For you, not for the agent; nothing here edits a document.

```sh
npx bareoffice verify report.docx                  # ok, or each problem
npx bareoffice history report.docx                 # every change, then counts per day and actor
npx bareoffice export report.docx handover/        # the log and the public key, to give to someone
npx bareoffice verify report.docx --from handover/ # their check, with the document and that folder
```

Exit code 0 is fine, 1 means `verify` found a problem, 2 means the command could not run. The exported log holds the document's words.

## What you get

- **Read.** A doc becomes chunks, one per paragraph of the body; headers, footers, footnotes, endnotes and comments are not read. Each chunk has a stable ID that survives inserts and deletes. `read(doc, from, to)` returns their text, all of it or a stretch.
- **Edit.** Replace, insert and delete paragraph text, and move plain paragraphs (each keeps its ID, history and look), one change or a list: every change in a list is checked before any is written. Edits change the file in place and never rebuild it, so the rest of the file stays byte-identical. If the document has Track Changes switched on, replace, insert and delete are written as Word tracked changes, for a person to accept or reject (moving is left to Word).
- **Find and cite.** `find(doc, text)` returns the chunks that hold the text. `cite(doc, chunk, quote)` proves the exact quote sits inside that chunk, and the chunk inside that exact version of the doc (Merkle proof). `checkCite` checks a citation offline, without the document: the quote is inside the chunk, and the chunk is under the `doc_root` the citation itself names. It cannot tell you that root is real, so compare `doc_root` with one you trust, such as the one on a ledger line.
- **Verify.** One call replays the log and checks every link, every signature, and that the file on disk matches.
- **History.** The full before → after timeline of any paragraph: who changed it, and when.

## It tells you the truth

- **Edits made outside bareoffice are caught.** If a person or another tool changes the file, the next open logs every changed chunk, before → after, with actor `unknown`.
- **The log is kept apart from the document.** The store is `~/.bareoffice/`, and bareoffice refuses document paths into it (matched case-sensitively, so a path in different letter case gets past on macOS and Windows disks). An agent with its own shell can still reach it, so close that door on your side.
- **Known limits are written down, not hidden.** It is tamper-evident, not tamper-proof, and it is not proof against prompt injection. It does not vet files either: scan files you don't trust before you hand them over. See the threat model in [bareoffice.context.md](bareoffice.context.md).

## bare suite

- **Hands** · [barebrowse](https://github.com/hamr0/barebrowse) · [baremobile](https://github.com/hamr0/baremobile) · [beeperbox](https://github.com/hamr0/beeperbox) · **bareoffice**
- **Rails** · [bareagent](https://github.com/hamr0/bareagent) · [bareguard](https://github.com/hamr0/bareguard) · [barebox](https://github.com/hamr0/barebox) · [litectx](https://github.com/hamr0/litectx)
- **Apps** · [fwdloop](https://github.com/hamr0/fwdloop) · [bareloop](https://github.com/hamr0/bareloop)

→ [The whole suite](https://github.com/hamr0)

## Docs

- **[bareoffice.context.md](bareoffice.context.md)**: the full contract: every function, the command line, the threat model, the gotchas.

## License

Apache License, Version 2.0. See [LICENSE](LICENSE) and [NOTICE](NOTICE).
