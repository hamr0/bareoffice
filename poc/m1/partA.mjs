// One agent run. node poc/m1/partA.mjs <A1..A28|probe> <model> <run number>
// The server is src/mcp/server.js; M1_SERVER names another one.
// M1_BASE: run folders and stores. M1_WORK: where the agent's document folders are made (its path is shown to the agent).
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { CASES, build } from './cases.mjs';

const here = path.dirname(fileURLToPath(import.meta.url));
const [name, model, n] = process.argv.slice(2);
if (!(name === 'probe' || CASES[name]) || !model || !n) { console.error('usage: partA.mjs <A1..A28|probe> <model> <run number>'); process.exit(2); }
const BASE = process.env.M1_BASE ?? path.join(os.tmpdir(), 'm1poc');
const WORK = process.env.M1_WORK ?? os.tmpdir();
const ACTOR = 'claude-code';
const SERVER = path.resolve(process.env.M1_SERVER ?? path.join(here, '../../src/mcp/server.js'));
const TOOLS = ['open', 'read', 'find', 'edit', 'cite', 'checkCite', 'verify', 'history'].map((t) => `mcp__bareoffice__${t}`);

const run = path.join(BASE, 'runs', `${name}-${model}-${n}`);
if (fs.existsSync(run)) { console.error(`${run} exists: a run is never overwritten`); process.exit(2); }
fs.mkdirSync(run, { recursive: true });
fs.mkdirSync(WORK, { recursive: true });
const work = fs.realpathSync(fs.mkdtempSync(path.join(WORK, 'docs-')));
const store = path.join(run, 'store');

let prompt = 'Besides your tool definitions, were you given any instructions files, memory, notes about the user or a project? Quote them, or reply NONE.';
let file = null;
if (name !== 'probe') {
  file = build(name, work);
  fs.copyFileSync(file, path.join(run, 'before.docx'));
  prompt = CASES[name].prompt(file);
}
const env = { BAREOFFICE_HOME: store };
const hook = [];
if (CASES[name]?.person) {
  hook.push('--import', path.join(here, 'person.mjs'));
  Object.assign(env, { M1_PERSON_FILE: file, M1_PERSON_MARK: path.join(run, 'person.mark') });
}
const config = path.join(run, 'mcp.json');
fs.writeFileSync(config, JSON.stringify({ mcpServers: { bareoffice: { command: process.execPath, args: [...hook, SERVER, '--actor', ACTOR], env } } }));
fs.writeFileSync(path.join(run, 'meta.json'), JSON.stringify({ case: name, model, run: Number(n), file, store, actor: ACTOR, prompt }, null, 1));

// nothing of the session that starts this script goes to the child
const childEnv = Object.fromEntries(Object.entries(process.env).filter(([k]) => !/^(CLAUDECODE|CLAUDE_CODE_(?!OAUTH)|CLAUDE_EFFORT|CLAUDE_AGENT|CLAUDE_PID|BAREOFFICE|AI_AGENT)/.test(k)));
Object.assign(childEnv, { BAREOFFICE_HOME: store, CLAUDE_CODE_DISABLE_CLAUDE_MDS: '1', CLAUDE_CODE_DISABLE_AUTO_MEMORY: '1', ENABLE_TOOL_SEARCH: 'false' });
const args = ['-p', '--model', model, '--strict-mcp-config', '--mcp-config', config, '--tools', '', '--allowedTools', TOOLS.join(','),
  '--permission-mode', 'dontAsk', '--setting-sources', '', '--disable-slash-commands', '--no-session-persistence',
  '--output-format', 'stream-json', '--verbose', '--max-budget-usd', '1.00'];
const started = Date.now();
const r = spawnSync('claude', args, { cwd: work, env: childEnv, input: prompt, encoding: 'utf8', timeout: 600_000, killSignal: 'SIGKILL', maxBuffer: 64 * 1024 * 1024 });
fs.writeFileSync(path.join(run, 'transcript.jsonl'), r.stdout ?? '');
fs.writeFileSync(path.join(run, 'stderr.txt'), r.stderr ?? '');
if (file) {
  fs.copyFileSync(file, path.join(run, 'after.docx'));
  const ledger = path.join(store, `${file}.jsonl`);
  if (fs.existsSync(ledger)) fs.copyFileSync(ledger, path.join(run, 'ledger.jsonl'));
}

const events = (r.stdout ?? '').split('\n').filter(Boolean).map((l) => { try { return JSON.parse(l); } catch { return {}; } });
const init = events.find((e) => e.subtype === 'init');
const stray = init?.tools.filter((t) => !TOOLS.includes(t)) ?? [];
const servers = init?.mcp_servers ?? [];
const clean = init && !stray.length && TOOLS.every((t) => init.tools.includes(t)) && servers.length === 1 && servers[0].name === 'bareoffice' && (init.plugins ?? []).every((p) => p.path === 'builtin'); // Claude Code's own plugins cannot be turned off
console.log(`run folder: ${run}`);
console.log(`exit ${r.status}${r.error ? ` (${r.error.code})` : ''} in ${Math.round((Date.now() - started) / 1000)} s`);
console.log(`init tools: ${init?.tools.join(' ') ?? '(no init event)'}`);
console.log(`init mcp: ${JSON.stringify(servers)} plugins: ${JSON.stringify(init?.plugins)} skills: ${JSON.stringify(init?.skills)} memory_paths: ${JSON.stringify(init?.memory_paths)}`);
console.log(`isolation: ${clean ? 'ok' : 'NOT CLEAN: this run does not count'}`);
if (name === 'probe') console.log(events.find((e) => e.type === 'result')?.result ?? r.stderr);
else console.log(`judge: node ${path.join(here, 'judge.mjs')} ${run}`);
process.exit(clean ? 0 : 1);
