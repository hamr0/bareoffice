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
  <img src="https://img.shields.io/badge/status-WIP-orange" alt="status: WIP">
  <img src="https://img.shields.io/badge/deps-zero-2a4f8c" alt="zero runtime dependencies">
</p>

**Give an agent hands for office files. Every change is traced to the cell.**

Agents read and edit documents all day, and today that means a full office suite or a one-off script. Neither one leaves a trail you can trust. bareoffice is a small headless library, CLI and MCP server. Any agent can read docx, xlsx and csv files and make content edits through it. Every change is recorded before → after, per paragraph and per cell, in a signed, hash-chained log the agent can't quietly rewrite.

No UI and no formatting tools. The frontier labs already do that well. This is the missing piece underneath: office access for agents that is easy, works with any agent, and can be traced every time.

## What you get

- **Read.** A doc becomes chunks: paragraphs, cells, rows. Each chunk has a stable ID that survives inserts and deletes.
- **Edit.** Replace, insert and delete text, or set cells. Edits change the file in place and never rebuild it, so the rest of the file stays byte-identical.
- **Find and cite.** `find(doc, text)` returns the chunks that hold the text. `cite(doc, chunk, quote)` proves the exact quote sits inside that chunk, and the chunk inside that exact version of the doc (Merkle proof). `checkCite` confirms all of it offline, without trusting the agent.
- **Verify.** One call replays the log and checks every link, every signature, and that the file on disk matches.
- **History.** The full before → after timeline of any cell or paragraph: who changed it, and when.

## It tells you the truth

- **Edits made outside bareoffice are caught.** If a person or another tool changes the file, the next open logs every changed chunk, before → after, with actor `unknown`.
- **The audit lives out of the agent's reach.** The store is `~/.bareoffice/`, the MCP server is its only writer, and code refuses every path into it.
- **The agent can't choose its name.** The actor is fixed when bareoffice starts.
- **Values come out in a form that can't be misread** by default (`clean`: `1250`, `0.15`, `2026-12-11`), or `raw` exactly as stored. Proofs always use the raw bytes.
- **Known limits are written down, not hidden.** It is tamper-evident, not tamper-proof, and it is not proof against prompt injection. See the PRD's "Known limits".

## Status

Work in progress. Module 0, the go/no-go POC on docx, passed. It edits in place across split runs, a whole-file LibreOffice rewrite shows up as 1–2 changes instead of hundreds, tampering is caught, and IDs survive inserts. The results are in the [PRD](docs/product/prd.md#5-go--no-go-module-0-on-docx).

Next up: the real docx core, then the CLI + MCP, xlsx, big CSV, OpenTimestamps stamps, read-only pptx/odt/pdf, and an optional Tessera witness.

## bare suite

- **Hands** · [barebrowse](https://github.com/hamr0/barebrowse) · [baremobile](https://github.com/hamr0/baremobile) · [beeperbox](https://github.com/hamr0/beeperbox) · **bareoffice**
- **Rails** · [bareagent](https://github.com/hamr0/bareagent) · [bareguard](https://github.com/hamr0/bareguard) · [barebox](https://github.com/hamr0/barebox) · [litectx](https://github.com/hamr0/litectx)
- **Apps** · [fwdloop](https://github.com/hamr0/fwdloop) · [bareloop](https://github.com/hamr0/bareloop)

→ [The whole suite](https://github.com/hamr0)

## Docs

- **[PRD](docs/product/prd.md)**: problem, decisions, trust model, go/no-go results, modules, open questions.

## License

Apache License, Version 2.0. See [LICENSE](LICENSE) and [NOTICE](NOTICE).
