// The bareoffice MCP server over stdio: node server.js --actor <name> [--folder <path>]. This file is the main thread: the
// settings, protocol.js, the input check, and the limit on each call (D40). The calls run in worker.js, one at a time; the
// open documents held here are the ones that count. The actor is fixed here (D20): no tool takes a name.
// stdout carries protocol messages only; everything else goes to stderr.
import fs from 'node:fs';
import { parseArgs } from 'node:util';
import { Worker } from 'node:worker_threads';
import { checkActor, guardPath } from '../guard.js';
import { VERSION } from '../store.js';
import { createProtocol, serve } from './protocol.js';
import { validate } from './schema.js';
import { createTools, FREE, WRITING, STOPPED, UNTRUSTED } from './tools.js';

// The tests shorten the limit with a global, which only code loaded into this process can set: no argument, no variable.
const limit = () => /** @type {any} */ (globalThis).bareofficeTestLimitMs ?? 10_000;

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
  process.stderr.write(`${/** @type {Error} */ (e).message}\nusage: bareoffice mcp --actor <name> [--folder <path>]\n`);
  process.exit(2);
}

const tools = createTools(config); // the list and the input schemas; nothing runs in this thread
const answer = (/** @type {string} */ text, /** @type {boolean} */ isError) => ({ content: [{ type: 'text', text }], isError });
const stop = new AbortController();

/** The open documents, as they were after the last finished call. @type {Map<string, import('../types.js').Doc>} */
const docs = new Map();
/** @type {Worker | undefined} */ let worker;
function start() {
  const w = new Worker(new URL('./worker.js', import.meta.url), { workerData: { config, docs }, stdout: true });
  w.stdout.pipe(process.stderr, { end: false }); // whatever a worker prints: stdout is the protocol's
  w.on('error', (e) => process.stderr.write(`${e.stack ?? e}\n`));
  w.on('exit', () => { if (worker === w) worker = undefined; });
  return w;
}
worker = start();

/**
 * One call in the worker. The limit runs from the moment the worker takes it up; a call that has begun to write by then is
 * waited for, and one in an unzip is stopped as soon as the worker is out of it. Rejects for a bug in the call and for a
 * worker that died.
 * @param {string} name @param {Record<string, unknown>} args
 * @returns {Promise<object>}
 */
function run(name, args) {
  if (stop.signal.aborted) return Promise.resolve(answer('not run: the server is stopping. Nothing was written', true));
  const w = (worker ??= start());
  const flag = new Int32Array(new SharedArrayBuffer(4));
  return new Promise((resolve, reject) => {
    /** @type {NodeJS.Timeout | undefined} */ let timer;
    let ms = 0;
    const end = () => { clearTimeout(timer); w.off('message', onMessage); w.off('exit', onExit); };
    const onExit = () => { end(); reject(new Error('the worker died during a call')); };
    const stopCall = () => {
      end();
      worker = start();
      w.terminate();
      resolve(answer(`stopped after ${ms / 1000} seconds: nothing was written. Try fewer edits in a call; if it is still stopped, this file is too slow to handle here`, true));
    };
    const onTime = () => {
      let was;
      do was = Atomics.load(flag, 0);
      while (was !== WRITING && Atomics.compareExchange(flag, 0, was, STOPPED) !== was); // writing: its real answer will come
      if (was === FREE) stopCall(); // in an unzip it is not to be ended: it says when it is out
    };
    const onMessage = (/** @type {any} */ m) => {
      if (m.started) { ms = limit(); timer = setTimeout(onTime, ms); return; }
      if (Atomics.load(flag, 0) === STOPPED) return stopCall(); // { stopped: true }; nothing of a stopped call is its answer
      end();
      for (const [file, doc] of m.docs) docs.set(file, doc);
      if (m.bug) reject(m.bug); else resolve(m.answer);
    };
    w.postMessage({ name, args, flag }); // first: if it throws (arguments too deeply nested to copy), no listener is left behind
    w.on('message', onMessage);
    w.on('exit', onExit);
  });
}
/** The calls so far, run in the order they came. @type {Promise<unknown>} */
let queue = Promise.resolve();

const protocol = createProtocol({
  serverInfo: { name: 'bareoffice', title: 'bareoffice', version: VERSION },
  instructions: `Read and edit Word (.docx) documents, with a signed log of every change. Pass the absolute file path to every tool; open a file first. A document is a list of paragraphs, each with a chunk ID. Every change is logged under the name in "loggedAs", which is set when the server starts. ${UNTRUSTED}`,
  listTools: () => tools.map(({ run, ...t }) => t),
  callTool: (name, args) => {
    const tool = tools.find((t) => t.name === name);
    if (!tool) return null;
    const bad = validate(tool.inputSchema, args);
    if (bad) return answer(bad, true);
    const made = queue.then(() => run(name, args));
    queue = made.catch(() => {});
    return made;
  },
  log: (line) => process.stderr.write(`${line}\n`),
});

for (const signal of ['SIGTERM', 'SIGINT']) process.on(signal, () => stop.abort());
process.stdout.on('error', () => stop.abort()); // the client is gone
await serve({ input: process.stdin, write: (s) => process.stdout.write(s), protocol, signal: stop.signal });
await queue; // the call in hand; after the end of input, every call read
await worker?.terminate();
