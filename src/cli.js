#!/usr/bin/env node
// The operator's command line (D25, D35): mcp, verify, history, export. Nothing here edits; agents use the MCP server or the
// library. Exit codes: 0 fine, 1 verify found a problem, 2 the command could not run.
// Whatever comes from a document, a log, a key folder or a path is printed through show(): it must not reach the terminal raw.
import { createPublicKey } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { parseArgs } from 'node:util';
import { verify, history } from './index.js';
import { checkLedger } from './check.js';
import { guardPath, isBug } from './guard.js';
import { sha } from './merkle.js';
import { ledgerPath, publicKey, readSettled } from './store.js';

const USAGE = `usage:
  bareoffice mcp --actor <name> [--folder <path>]   the MCP server, over stdio
  bareoffice verify <file>                          check the document against its log
  bareoffice verify <file> --from <folder>          the same, against an exported copy
  bareoffice history <file>                         every event, then the counts per day and actor
  bareoffice export <file> <folder>                 copy the log and the public key into a folder
  bareoffice --help
`;

/** Control, format and line-separator characters as visible codes, so nothing printed can drive the terminal or fake a line. */
const show = (/** @type {unknown} */ s) => String(s).replace(/[\p{Cc}\p{Cf}\u2028\u2029]/gu, (c) => `\\u{${/** @type {number} */ (c.codePointAt(0)).toString(16)}}`);
const say = (/** @type {string} */ line) => process.stdout.write(`${line}\n`);
const warn = (/** @type {string} */ line) => process.stderr.write(`${line}\n`);

/** Relative to the current directory. `~...` and the empty string stay as they are, for the path guard to refuse. */
const absolute = (/** @type {string} */ p) => (p === '' || p.startsWith('~') ? p : path.resolve(p));
const guarded = (/** @type {string} */ p) => guardPath(absolute(p));
const fingerprint = (/** @type {import('node:crypto').KeyObject} */ pub) => `sha256:${sha(pub.export({ type: 'spki', format: 'der' }))}`;

/** The public key of an exported folder, or null when there is none. @param {string} file */
function exportedKey(file) {
  if (!fs.existsSync(file)) return null;
  const pem = fs.readFileSync(file);
  let key;
  try { key = createPublicKey(pem); } catch { /* refused below */ }
  if (key?.asymmetricKeyType !== 'ed25519') throw new Error(`not an ed25519 public key: ${file}`);
  return key;
}

/** @param {string} file @param {string} [from] a folder `export` wrote; the store is then neither read nor made */
function verifyCommand(file, from) {
  const real = guarded(file);
  let result;
  if (from === undefined) result = verify(real);
  else {
    const folder = guarded(from);
    const ledger = guardPath(path.join(folder, `${path.basename(real)}.jsonl`));
    if (!fs.existsSync(ledger)) result = { ok: false, problems: [`no log for this file: looked for ${ledger}`] };
    else {
      const pub = exportedKey(guardPath(path.join(folder, 'key.pub')));
      const checked = checkLedger({ real, ledger, pub, samePath: false });
      result = checked.result;
      if (typeof checked.madeFor === 'string') say(`log made for: ${show(checked.madeFor)}`); // a damaged first line names none
      if (pub) say(`key: ${fingerprint(pub)}\nCompare it with the one the operator gives you: whoever swaps the log and key.pub together can forge an export.`);
    }
  }
  if (!result.ok) process.exitCode = 1;
  const n = result.problems.length;
  say(`${show(real)}: ${result.ok ? 'ok' : `${n} problem${n === 1 ? '' : 's'}`}`);
  for (const p of result.problems) say(`  ${show(p)}`);
  for (const r of result.redacted ?? []) say(`  blanked text, not a problem: line ${r.line}, ${show(r.hash)}`);
}

// what is counted, in the order it is printed; an edit is any of the four ops
const KINDS = { edit: ['edit', 'edits'], open: ['open', 'opens'], quote: ['quote', 'quotes'], outside: ['outside change', 'outside changes'] };
const KIND = new Map([['replace', 'edit'], ['insertAfter', 'edit'], ['insertBefore', 'edit'], ['delete', 'edit'], ['open', 'open'], ['cite', 'quote'], ['outside', 'outside']]);

/** @param {string} file */
function historyCommand(file) {
  const real = guarded(file);
  const listed = (/** @type {string[]} */ problems) => problems.map((p) => `  ${show(p)}`).join('\n');
  let events;
  try { events = history(real); } catch (e) {
    // with no log, and when verify finds nothing, the error is its own: a missing log is refused, a bug stays a bug
    const found = fs.existsSync(ledgerPath(real)) ? verify(real) : undefined;
    if (!found || found.ok) throw e;
    process.exitCode = 2;
    return warn(`the log cannot be read. verify finds:\n${listed(found.problems)}`);
  }
  const checked = verify(real);
  const words = (/** @type {string|null} */ t) => (t === null ? '(redacted)' : show(t));
  /** @type {Map<string, Map<string, Record<string, number>>>} day, then actor, in the order they first appear */ const days = new Map();
  for (const e of events) {
    say(`${show(e.seq)}  ${show(e.ts)}  ${show(e.actor)}  ${show(e.op)}`);
    for (const c of e.changes) {
      const at = `     ${show(c.addr)}`;
      if (e.op === 'cite') { say(`${at} quote: ${words(e.quote ?? null)}`); continue; }
      if (c.before !== null) say(`${at} before: ${words(c.before_text)}`);
      if (c.after !== null) say(`${at} after:  ${words(c.after_text)}`);
    }
    const kind = KIND.get(e.op);
    if (!kind) continue; // not an op of ours: the warning below says the log is bad
    const day = String(e.ts).slice(0, 10); // the log's times are UTC
    const actors = days.get(day) ?? new Map();
    days.set(day, actors);
    const counts = actors.get(e.actor) ?? {};
    actors.set(e.actor, counts);
    counts[kind] = (counts[kind] ?? 0) + 1;
  }
  say('');
  for (const [day, actors] of days) {
    for (const [actor, counts] of actors) {
      const list = Object.entries(KINDS).filter(([k]) => counts[k]).map(([k, [one, many]]) => `${counts[k]} ${counts[k] === 1 ? one : many}`);
      say(`${show(day)}  ${show(actor)}: ${list.join(', ')}`);
    }
  }
  if (!checked.ok) warn(`\nWARNING: verify finds a problem, so the list above may be incomplete or wrong:\n${listed(checked.problems)}`);
}

/** Copy the ledger and the public key into `to`. Overwrites nothing; a failure leaves nothing of its own behind. @param {string} file @param {string} to */
function exportCommand(file, to) {
  const real = guarded(file);
  const folder = guarded(to);
  const ledger = ledgerPath(real);
  if (!fs.existsSync(ledger)) throw new Error('no log for this file');
  const pub = publicKey();
  if (!pub) throw new Error('key.pub missing from the store');
  const pem = Buffer.from(pub.export({ type: 'spki', format: 'pem' })); // made from the public key: it cannot hold the private one
  const data = readSettled(ledger, () => fs.readFileSync(ledger));
  const out = guardPath(path.join(folder, `${path.basename(real)}.jsonl`));
  const keyOut = guardPath(path.join(folder, 'key.pub'));
  if (fs.existsSync(out)) throw new Error(`already there, not overwritten: ${out}`);
  const hasKey = fs.existsSync(keyOut);
  if (hasKey && !fs.readFileSync(keyOut).equals(pem)) throw new Error(`a different key.pub is already there, nothing written: ${keyOut}`);
  /** @type {string[]} */ const missing = []; // the folders to be made, deepest first
  for (let d = folder; !fs.existsSync(d); d = path.dirname(d)) missing.push(d);
  /** @type {string[]} */ const made = [];
  const write = (/** @type {string} */ p, /** @type {Buffer} */ bytes, /** @type {number} */ mode) => {
    const fd = fs.openSync(p, 'wx', mode); // fails if something appeared meanwhile, which is then not ours to remove
    made.push(p);
    try { fs.writeFileSync(fd, bytes); } finally { fs.closeSync(fd); }
  };
  try {
    fs.mkdirSync(folder, { recursive: true });
    write(out, data, 0o600);
    if (!hasKey) write(keyOut, pem, 0o644);
  } catch (e) {
    for (const p of made) fs.rmSync(p, { force: true });
    for (const d of missing) try { fs.rmdirSync(d); } catch { /* never made, or no longer empty */ }
    throw e;
  }
  say(`wrote ${show(out)}`);
  say(hasKey ? `${show(keyOut)} was already there, with the same key` : `wrote ${show(keyOut)}`);
  say(`key: ${fingerprint(pub)}`);
  say("The log holds the document's words: hand it over with the same care as the document.");
}

/** A command line that cannot be run. @param {string} [why] */
function usage(why) {
  if (why) warn(show(why));
  process.stderr.write(USAGE);
  process.exitCode = 2;
}

/** @param {string[]} argv */
function main(argv) {
  const [command, ...args] = argv;
  if (command === '--help') return void process.stdout.write(USAGE);
  const wanted = new Map([['verify', 1], ['history', 1], ['export', 2]]).get(command);
  if (wanted === undefined) return usage(command === undefined ? undefined : `unknown command: ${command}`);
  let parsed;
  try {
    parsed = parseArgs({ args, allowPositionals: true, options: { help: { type: 'boolean' }, ...(command === 'verify' ? { from: { type: 'string', multiple: true } } : {}) } });
  } catch (e) { return usage(/** @type {Error} */ (e).message); }
  const { positionals, values } = parsed;
  if (values.help) return void process.stdout.write(USAGE);
  const from = /** @type {string[]|undefined} */ (values.from);
  if (from && from.length > 1) return usage('--from given more than once');
  if (positionals.length !== wanted) return usage(`${command} takes ${wanted === 1 ? '<file>' : '<file> <folder>'}`);
  if (command === 'verify') verifyCommand(positionals[0], from?.[0]);
  else if (command === 'history') historyCommand(positionals[0]);
  else exportCommand(positionals[0], positionals[1]);
}

if (process.argv[2] === 'mcp') {
  process.argv.splice(2, 1); // the server reads its own arguments from here
  await import('./mcp/server.js');
} else {
  // A reader that stops early (`| head`) is not an error. No process.exit() anywhere above: it would cut off output still in a pipe.
  for (const stream of [process.stdout, process.stderr]) {
    stream.on('error', (e) => { if (/** @type {any} */ (e).code !== 'EPIPE') process.exitCode = 2; });
  }
  try { main(process.argv.slice(2)); } catch (e) {
    process.exitCode = 2;
    // a fault in bareoffice shows where it happened; a refusal is only its message
    warn(isBug(e) ? String(/** @type {Error} */ (e).stack).split('\n').map(show).join('\n') : show(/** @type {Error} */ (e).message));
  }
}
