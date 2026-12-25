// The worker thread of server.js: runs the tools of tools.js, one call at a time, as the server posts them. The library is
// synchronous, so a call can only be stopped from outside, by ending this thread; the two gates keep that safe (D40).
import { parentPort, workerData } from 'node:worker_threads';
import { isBug } from '../guard.js';
import { setWriteGate } from '../store.js';
import { setUnzipGate } from '../zip.js';
import { createTools, FREE, WRITING, STOPPED, UNZIPPING } from './tools.js';

const MAX_MESSAGE = 2000;
const STOP = 'the call was stopped: nothing is written';
const port = /** @type {import('node:worker_threads').MessagePort} */ (parentPort);
/** @type {Map<string, import('../types.js').Doc>} */
const docs = workerData.docs;
const tools = createTools(workerData.config, docs);
// What the server has of each handle: `open` makes a new handle, and a write gives its handle a new chunk list.
const sent = new WeakMap([...docs.values()].map((d) => [d, d.ids]));
const answer = (/** @type {string} */ text, /** @type {boolean} */ isError) => ({ content: [{ type: 'text', text }], isError });

port.on('message', (/** @type {{name: string, args: any, flag: Int32Array}} */ { name, args, flag }) => {
  setWriteGate(() => {
    if (Atomics.compareExchange(flag, 0, FREE, WRITING) === STOPPED) throw new Error(STOP);
  });
  setUnzipGate((unzip) => {
    if (Atomics.compareExchange(flag, 0, FREE, UNZIPPING) === STOPPED) throw new Error(STOP);
    try { return unzip(); } finally {
      // only from UNZIPPING: a call that is writing stays WRITING. STOPPED: the server waits to end this thread, so it is told
      // here; some callers catch errors and go on, and the rest of the call can be long
      if (Atomics.compareExchange(flag, 0, UNZIPPING, FREE) === STOPPED) { port.postMessage({ stopped: true }); throw new Error(STOP); }
    }
  });
  port.postMessage({ started: true });
  let out;
  try {
    out = { answer: answer(JSON.stringify(/** @type {typeof tools[number]} */ (tools.find((t) => t.name === name)).run(args)), false) };
  } catch (e) {
    // a fault of ours is a protocol error, never a refusal of the document
    out = isBug(e) ? { bug: e } : { answer: answer(String(/** @type {Error} */ (e)?.message ?? e).slice(0, MAX_MESSAGE), true) };
  }
  // also after a failed call: a list that was partly written has changed its handle
  const changed = [...docs].filter(([, d]) => sent.get(d) !== d.ids);
  for (const [, d] of changed) sent.set(d, d.ids);
  port.postMessage({ ...out, docs: changed });
});
