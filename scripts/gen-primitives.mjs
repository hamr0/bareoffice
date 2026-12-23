#!/usr/bin/env node
// borrowed-from: mailproof scripts/gen-primitives.mjs@de6bed1b3c1ce86509ce70aef89b37f0ce505126 (copied, adapted: header only; D14)
// Thin entry: the real generator is vendored byte-identically at
// scripts/primitives-core.mjs (pinned by scripts/primitives-core.hashes.json via test/primitives-core.test.js).
// See docs/product/prd.md D24 (primitives.json).
import { run } from './primitives-core.mjs';
import config from '../primitives.config.mjs';
await run(config);
