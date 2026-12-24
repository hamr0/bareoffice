// The bareoffice MCP server over stdio: node server.js --actor <name> [--folder <path>]. This file is start-up only: the
// settings, then the tools of tools.js served by protocol.js. The actor is fixed here (D20): no tool takes a name.
// stdout carries protocol messages only; everything else goes to stderr.
import fs from 'node:fs';
import { parseArgs } from 'node:util';
import { checkActor, guardPath, isBug } from '../guard.js';
import { createProtocol, serve } from './protocol.js';
import { validate } from './schema.js';
import { createTools, UNTRUSTED } from './tools.js';

const MAX_MESSAGE = 2000;

/** The arguments, checked. parseArgs refuses unknown ones, bare words and a flag with no value. @param {string[]} args */
function settings(args) {
  const option = /** @type {const} */ ({ type: 'string', multiple: true });
  const { values } = parseArgs({ args, options: { actor: option, folder: option } });
  for (const [name, given] of Object.entries(values)) if (given.length > 1) throw new Error(`--${name} given more than once`);
  const actor = values.actor?.[0];
  checkActor(actor);
  if (!values.folder) return { actor: /** @type {string} */ (actor) };
  const folder = guardPath(values.folder[0]);
  if (!fs.statSync(folder).isDirectory()) throw new Error(`--folder is not a directory: ${folder}`);
  return { actor: /** @type {string} */ (actor), folder };
}

/** @type {ReturnType<typeof settings>} */ let config;
try { config = settings(process.argv.slice(2)); } catch (e) {
  process.stderr.write(`${/** @type {Error} */ (e).message}\nusage: node server.js --actor <name> [--folder <path>]\n`);
  process.exit(2);
}

const tools = createTools(config);
const answer = (/** @type {string} */ text, /** @type {boolean} */ isError) => ({ content: [{ type: 'text', text }], isError });
const protocol = createProtocol({
  serverInfo: { name: 'bareoffice', title: 'bareoffice', version: JSON.parse(fs.readFileSync(new URL('../../package.json', import.meta.url), 'utf8')).version },
  instructions: `Read and edit Word (.docx) documents, with a signed log of every change. Pass the absolute file path to every tool; open a file first. A document is a list of paragraphs, each with a chunk ID. Every change is logged under the name in "loggedAs", which is set when the server starts. ${UNTRUSTED}`,
  listTools: () => tools.map(({ run, ...t }) => t),
  callTool: (name, args) => {
    const tool = tools.find((t) => t.name === name);
    if (!tool) return null;
    const bad = validate(tool.inputSchema, args);
    if (bad) return answer(bad, true);
    try { return answer(JSON.stringify(tool.run(args)), false); } catch (e) {
      if (isBug(e)) throw e; // a fault of ours is a protocol error, never a refusal of the document
      return answer(String(/** @type {Error} */ (e)?.message ?? e).slice(0, MAX_MESSAGE), true);
    }
  },
  log: (line) => process.stderr.write(`${line}\n`),
});

const stop = new AbortController();
for (const signal of ['SIGTERM', 'SIGINT']) process.on(signal, () => stop.abort());
process.stdout.on('error', () => stop.abort()); // the client is gone
await serve({ input: process.stdin, write: (s) => process.stdout.write(s), protocol, signal: stop.signal });
