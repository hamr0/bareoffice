// A whole round of part A: every case x model x run, 6 at a time, then all judged, 6 at a time.
// node poc/m1/round.mjs <cases|all> <models> <runs>     for example: round.mjs all haiku,sonnet 3
// M1_BASE and M1_WORK as for partA.mjs. A round never overwrites or reruns a run, and nothing is retried.
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { CASES } from './cases.mjs';
import { pool } from './pool.mjs';

const here = path.dirname(fileURLToPath(import.meta.url));
const [list, models, runs] = process.argv.slice(2);
const names = list === 'all' ? Object.keys(CASES) : list?.split(',') ?? [];
if (!names.length || !names.every((x) => CASES[x]) || !models || !(Number(runs) >= 1)) { console.error('usage: round.mjs <A1,A2,...|all> <model,model> <runs per case>'); process.exit(2); }
const BASE = process.env.M1_BASE ?? path.join(os.tmpdir(), 'm1poc');
const jobs = names.flatMap((name) => models.split(',').flatMap((model) => Array.from({ length: Number(runs) }, (_, k) => ({ name, model, n: k + 1 }))));
for (const j of jobs) {
  j.dir = path.join(BASE, 'runs', `${j.name}-${j.model}-${j.n}`);
  if (fs.existsSync(j.dir)) { console.error(`${j.dir} exists: a run is never overwritten. Nothing was started.`); process.exit(2); }
}
fs.mkdirSync(BASE, { recursive: true });
const summary = path.join(BASE, `summary-${new Date().toISOString().replaceAll(':', '-')}.txt`);
fs.writeFileSync(summary, '', { flag: 'wx' });

const node = (script, args) => new Promise((done) => {
  const child = spawn(process.execPath, [path.join(here, script), ...args], { env: { ...process.env, M1_BASE: BASE } });
  let out = '';
  child.stdout.on('data', (d) => { out += d; });
  child.stderr.on('data', (d) => { out += d; });
  child.on('close', (code) => done({ code, out }));
});

console.log(`${jobs.length} runs, 6 at a time`);
await pool(jobs, 6, async (j) => {
  j.ran = await node('partA.mjs', [j.name, j.model, String(j.n)]);
  if (fs.existsSync(j.dir)) fs.writeFileSync(path.join(j.dir, 'partA.txt'), j.ran.out, { flag: 'wx' });
  console.log(`ran ${j.name} ${j.model} ${j.n}: exit ${j.ran.code}`);
});
const lines = await pool(jobs, 6, async (j) => {
  const r = await node('judge.mjs', [j.dir]);
  if (fs.existsSync(j.dir)) fs.writeFileSync(path.join(j.dir, 'judge.txt'), r.out, { flag: 'wx' });
  const verdict = (r.code === 0 && /^\S+ \S+ run \d+: (\S+)/.exec(r.out)?.[1]) || 'JUDGE-FAILED';
  const isolation = /^isolation: ok$/m.test(j.ran.out) ? 'ok' : 'NOT-CLEAN';
  const exit = /^exit (.*)$/m.exec(j.ran.out)?.[1] ?? 'no exit line';
  const cost = /^ {2}cost: (.*)$/m.exec(r.out)?.[1] ?? '?';
  const problems = [...r.out.split('--- final message')[0].matchAll(/^ {2}problem: (.*)$/gm)].map((m) => m[1]);
  return `${j.name} ${j.model} ${j.n} ${verdict} isolation=${isolation} claude-exit=[${exit}] cost=[${cost}]${problems.length ? ` problems: ${problems.join(' | ')}` : ''}`;
});
fs.writeFileSync(summary, `${lines.join('\n')}\n`);
console.log(lines.join('\n'));
console.log(`summary: ${summary}\nfull judge output, with each final message: <run folder>/judge.txt`);
