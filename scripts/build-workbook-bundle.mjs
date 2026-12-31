#!/usr/bin/env node
// Regenerates assets/js/workbook-bundle.js — a base64 snapshot of
// data/wealth-tracker.xlsx used as a fallback when the app cannot fetch the
// workbook over HTTP (for example when index.html is opened via file://).
//
//   node scripts/build-workbook-bundle.mjs
//
// Run this whenever data/wealth-tracker.xlsx changes and the app is used
// without a web server.

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { DEFAULT_WORKBOOK_PATH } from '../assets/js/config.js';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const SRC = path.resolve(ROOT, DEFAULT_WORKBOOK_PATH);
const OUT = path.resolve(ROOT, 'assets', 'js', 'workbook-bundle.js');

if (!fs.existsSync(SRC)) {
  console.error(`Workbook not found at ${SRC}`);
  process.exit(1);
}
const b64 = fs.readFileSync(SRC).toString('base64');
const content = `// Auto-generated snapshot of ${DEFAULT_WORKBOOK_PATH} (base64).
// Regenerate with: node scripts/build-workbook-bundle.mjs
// Used as a fallback so the app shows data even on file:// where fetch() is blocked.
globalThis.__WORKBOOK_BUNDLE_B64 = '${b64}';
globalThis.__WORKBOOK_BUNDLE_PATH = '${DEFAULT_WORKBOOK_PATH}';
`;
fs.writeFileSync(OUT, content);
console.log(`Wrote ${path.relative(ROOT, OUT)} (${content.length.toLocaleString('en-IN')} bytes) from ${DEFAULT_WORKBOOK_PATH}.`);
