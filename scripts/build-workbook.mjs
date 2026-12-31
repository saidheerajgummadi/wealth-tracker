#!/usr/bin/env node
// ---------------------------------------------------------------------------
// Creates data/wealth-tracker.xlsx.
//
//   npm run build:workbook                          (create only if missing)
//   npm run build:workbook -- --force               (regenerate from scratch)
//   npm run build:workbook -- --force --import FILE (seed from a legacy export)
//
// SAFETY: an existing workbook is NEVER overwritten unless --force is passed.
// ---------------------------------------------------------------------------

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import ExcelJS from 'exceljs';
import { DEFAULT_WORKBOOK_PATH, DEFAULT_LIABILITY_SEED } from '../assets/js/config.js';
import { buildWorkbookBuffer, parseWorkbook, InvalidWorkbookError } from '../assets/js/workbook.js';
import { createInitialWork, parsedToWork } from '../assets/js/mutations.js';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

function parseArgs(argv) {
  const opts = { force: false, importPath: '', out: DEFAULT_WORKBOOK_PATH, help: false };
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg === '--force' || arg === '-f') opts.force = true;
    else if (arg === '--help' || arg === '-h') opts.help = true;
    else if (arg === '--import' || arg === '-i') {
      opts.importPath = argv[++i] || '';
      if (!opts.importPath) throw new Error('--import requires a path to an .xlsx file.');
    } else if (arg.startsWith('--import=')) opts.importPath = arg.slice('--import='.length);
    else if (arg === '--out' || arg === '-o') {
      opts.out = argv[++i] || '';
      if (!opts.out) throw new Error('--out requires a path.');
    } else if (arg.startsWith('--out=')) opts.out = arg.slice('--out='.length);
    else throw new Error(`Unknown argument: ${arg}`);
  }
  return opts;
}

function usage() {
  console.log(`Usage: node scripts/build-workbook.mjs [options]

Options:
  --out <path>       Workbook path relative to the project root (default: data/wealth-tracker.xlsx)
  --import <path>    Seed from an existing workbook or legacy Google Sheets export (.xlsx)
  --force, -f        Overwrite the target workbook if it already exists
  --help, -h         Show this help

Without --force an existing workbook is left untouched.`);
}

async function main() {
  let opts;
  try {
    opts = parseArgs(process.argv.slice(2));
  } catch (err) {
    console.error(`Error: ${err.message}`);
    process.exitCode = 1;
    return;
  }
  if (opts.help) { usage(); return; }

  const outPath = path.isAbsolute(opts.out) ? opts.out : path.resolve(ROOT, opts.out);
  const outLabel = path.relative(ROOT, outPath) || outPath;

  if (fs.existsSync(outPath) && !opts.force) {
    console.log(`Workbook already exists at ${outLabel} — left untouched. (Use --force to regenerate.)`);
    return;
  }

  let work = createInitialWork();
  let importedSummary = '';
  if (opts.importPath) {
    const importPath = path.isAbsolute(opts.importPath) ? opts.importPath : path.resolve(process.cwd(), opts.importPath);
    if (!fs.existsSync(importPath)) {
      console.error(`Error: import file not found: ${importPath}`);
      process.exitCode = 1;
      return;
    }
    const bytes = fs.readFileSync(importPath);
    let parsed;
    try {
      parsed = await parseWorkbook(ExcelJS, bytes);
    } catch (err) {
      if (err instanceof InvalidWorkbookError) {
        console.error(`Error: ${err.message}`);
        process.exitCode = 1;
        return;
      }
      throw err;
    }
    work = parsedToWork(parsed, createInitialWork());
    const counts = Object.entries(parsed.ledgers).map(([k, v]) => `${k}=${v.length}`).join(', ');
    importedSummary = `Imported ${path.basename(importPath)} (${parsed.presentSheets.join(', ')}${counts ? ` | ${counts}` : ''}).`;
  }

  let buffer;
  try {
    buffer = await buildWorkbookBuffer(ExcelJS, work, { generatedAt: new Date().toISOString() });
  } catch (err) {
    console.error(`Error building workbook: ${err.message}`);
    process.exitCode = 1;
    return;
  }

  fs.mkdirSync(path.dirname(outPath), { recursive: true });
  fs.writeFileSync(outPath, Buffer.isBuffer(buffer) ? buffer : Buffer.from(buffer));

  const counts = [
    `Income ${work.income.length}`, `Expenses ${work.expenses.length}`, `Marriage ${work.marriageExpenses.length}`,
    `Investments ${work.investments.length}`, `Loans ${work.loans.length}`, `Loan Payments ${work.loanPayments.length}`,
    `Liabilities ${work.liabilities.length}`, `Liability Payments ${work.liabilityPayments.length}`,
    `Audit ${work.auditLog.length}`, `Access ${work.accessLog.length}`
  ].join(', ');
  const seeded = work.liabilities.some(l => l.id === DEFAULT_LIABILITY_SEED.liabilities[0].id);
  console.log(`${fs.existsSync(outPath) ? (opts.force ? 'Wrote' : 'Created') : 'Created'} ${outLabel} (${fs.statSync(outPath).size.toLocaleString('en-IN')} bytes).`);
  if (importedSummary) console.log(importedSummary);
  console.log(`Sheets: Dashboard, ledger tabs (including Pre-Marriage Assets, Post-Marriage Assets & Real Estate Assets), Categories & Lists, Access Log, Audit Log. Rows: ${counts}.`);
  if (seeded) console.log('Opening liability seed present: Debt ₹26,18,000.14 as of 2026-12 with 3 FY repayment summaries.');
}

main().catch(err => {
  console.error(`Unexpected error: ${err && err.stack ? err.stack : err}`);
  process.exitCode = 1;
});
