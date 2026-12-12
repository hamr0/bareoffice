// D24: the agent-facing files must not drift from the code. primitives.json is checked by `npm run check:primitives`
// (CI); this checks that bareoffice.context.md names every primitive and that every exported function is a primitive.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import * as bo from '../src/index.js';

const root = new URL('../', import.meta.url);
const read = (f) => fs.readFileSync(new URL(f, root), 'utf8');

test('primitives.json lists every exported function, and the context file names each one', () => {
  const names = JSON.parse(read('primitives.json')).primitives.map((p) => p.name).sort();
  assert.deepEqual(names, Object.keys(bo).sort(), 'an export without an @when block (or the reverse)');
  const context = read('bareoffice.context.md');
  for (const n of names) assert.ok(context.includes(`\`${n}(`), `bareoffice.context.md does not describe ${n}`);
});
