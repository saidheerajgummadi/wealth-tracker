import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import ExcelJS from 'exceljs';

import os from 'node:os';
import path from 'node:path';
import http from 'node:http';
import { startServer } from '../scripts/serve.mjs';
import {
  DEFAULT_LISTS, identifyAccessKey,
  detectPagesRepo, parseRepoInput, normalizeBranch, normalizeWorkbookPath, resolveActor
} from '../assets/js/config.js';
import { parseEnvText, readGitHubSecrets } from '../scripts/load-env.mjs';
import { writeStaticRuntimeConfig } from '../scripts/build-static-config.mjs';
import {
  computeMarriageSettlement, computeLoanTotals, computeLiabilityTotals,
  computeLiabilityFyTotals, computeOverview, parseStockMeta, parseFundSpec, parseFYInput,
  investmentPhase, loanForPayment, fyForDate, round2, computeFirePlan, requiredMonthlySip,
  formatSavingsSpec, parseSavingsSpec, formatINRCr,
  corpusIqAnnualRate, simulateCorpusIqPlan, solveCorpusIqPlanSip, corpusIqMfPresetCategories, corpusIqMfCagr,
  CORPUSIQ_ALLOCATION_PRESETS
} from '../assets/js/utils.js';
import {
  createInitialWork, hydrateWork, parsedToWork, buildImportData, applyOperation,
  ensureAccessSession, finalizeAccessSession, sweepStaleSessions
} from '../assets/js/mutations.js';
import { buildWorkbook, buildWorkbookBuffer, parseWorkbook, InvalidWorkbookError, ENCRYPTED_CELL_PREFIX } from '../assets/js/workbook.js';
import { GitHubClient, bytesToBase64, base64ToBytes, isConflictError } from '../assets/js/github.js';

function isNonEmptyCellValue(value) {
  return value !== null && value !== undefined && value !== '';
}
function isEncryptedCellValue(value) {
  return typeof value === 'string' && value.startsWith(ENCRYPTED_CELL_PREFIX);
}
async function loadRawWorkbook(bytes) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(bytes);
  return wb;
}

test('config helpers: repo, branch, path, pages detection, actor', () => {
  assert.equal(parseRepoInput('owner/repo').full, 'owner/repo');
  assert.equal(parseRepoInput('https://github.com/owner/repo.git').full, 'owner/repo');
  assert.equal(parseRepoInput('git@github.com:owner/repo.git').full, 'owner/repo');
  assert.equal(parseRepoInput('bad').ok, false);

  assert.equal(normalizeBranch('refs/heads/main').branch, 'main');
  assert.equal(normalizeBranch('bad branch').ok, false);
  assert.equal(normalizeWorkbookPath('data/wealth-tracker.xlsx').path, 'data/wealth-tracker.xlsx');
  assert.equal(normalizeWorkbookPath('../secret.xlsx').ok, false);
  assert.equal(normalizeWorkbookPath('data/file.csv').ok, false);

  const pages = detectPagesRepo({ hostname: 'gsaidheeraj.github.io', pathname: '/expenses-tracker/' });
  assert.equal(pages.full, 'gsaidheeraj/expenses-tracker');

  const dActor = resolveActor({ login: 'gsaidheeraj', name: 'Sai Dheeraj', email: '' }, 'auto');
  assert.equal(dActor.name, 'Dheeraj');
  assert.equal(dActor.email, 'saidheerajgummadi@gmail.com');

  const lActor = resolveActor({ login: 'someone', name: 'Other', email: '' }, 'Lasya');
  assert.equal(lActor.name, 'Lasya');
});

test('marriage settlement computes accurate net owed', () => {
  const res = computeMarriageSettlement([
    { amount: 100000, paidBy: 'Dheeraj', dheerajShare: 50000, lasyaShare: 50000 },
    { amount: 40000, paidBy: 'Lasya', dheerajShare: 10000, lasyaShare: 30000 }
  ]);
  assert.equal(res.totalAll, 140000);
  assert.equal(res.paidDAll, 100000);
  assert.equal(res.paidLAll, 40000);
  assert.equal(res.lasyaOwesDheeraj, 50000);
  assert.equal(res.dheerajOwesLasya, 10000);
  assert.equal(res.net, 40000);
  assert.equal(res.tone, 'lasya-owes');
});

test('loan & liability calculations and lookup helpers', () => {
  const loan = { id: 'loan_1', name: 'Home Loan', direction: 'Taken', principal: 100000, emi: 5000 };
  const payments = [
    { id: 'p1', loanId: 'loan_1', loanName: 'Home Loan', amount: 5000, principal: 3000, interest: 2000 },
    { id: 'p2', loanId: 'loan_1', loanName: 'Home Loan', amount: 5000, principal: 3500, interest: 1500 }
  ];
  const t = computeLoanTotals(loan, payments);
  assert.equal(t.totalPaid, 10000);
  assert.equal(t.principalPaid, 6500);
  assert.equal(t.interestPaid, 3500);
  assert.equal(t.outstanding, 93500);
  assert.equal(t.closed, false);
  assert.equal(loanForPayment(payments[0], [loan]).id, 'loan_1');

  const debtOverview = computeOverview({ loans: [loan], loanPayments: payments, liabilities: [] });
  assert.equal(debtOverview.outstandingTaken, 93500);
  assert.equal(debtOverview.totalLiabilitiesOutstanding, 93500);

  const ledgerOverview = computeOverview({
    income: [{ amount: 100000 }],
    expenses: [{ amount: 25000 }],
    marriageExpenses: [{ amount: 60000 }],
    investments: [], loans: [], liabilities: []
  });
  assert.equal(ledgerOverview.totalExpenses, 25000, 'Overview expenses must exclude marriage expenses');
  assert.equal(ledgerOverview.totalMarriage, 60000, 'Marriage expenses remain available separately');
  assert.equal(ledgerOverview.netCashflow, 75000);
  assert.equal(ledgerOverview.savingsRate, 75);

  const lia = { id: 'lia_debt', name: 'Debt', outstanding: 2618000.14, asOf: '2026-12' };
  const liaPayments = [
    { liabilityId: 'lia_debt', liabilityName: 'Debt', fy: '2023-24', principal: 4218.16, interest: 32812.84 },
    { liabilityId: 'lia_debt', liabilityName: 'Debt', fy: '2024-25', principal: 52559.06, interest: 392412.94 },
    { liabilityId: 'lia_debt', liabilityName: 'Debt', fy: '2025-26', principal: 72030.56, interest: 375941.44 }
  ];
  const liaT = computeLiabilityTotals(lia, liaPayments);
  assert.equal(liaT.outstanding, 2618000.14);
  assert.equal(liaT.count, 3);
  const fyTotals = computeLiabilityFyTotals(liaPayments);
  assert.equal(fyTotals.length, 3);
  assert.equal(fyTotals[0].fy, '2023-24');

  const meta = parseStockMeta('Pre-Marriage | Stocks | Qty: 42 | Avg Cost: 556.32 | LTP: 457.00 | P&L: -4171.44 | P&L %: -17.85');
  assert.equal(meta.qty, 42);
  assert.equal(meta.avg, 556.32);
  assert.equal(meta.ltp, 457);
  assert.equal(meta.pnl, -4171.44);
  assert.equal(meta.pnlPct, -17.85);
  assert.equal(parseFYInput('FY 2026/2027'), '2026-27');
  assert.equal(investmentPhase({ type: 'Existing Holding' }), 'Pre-Marriage');
  assert.equal(investmentPhase({ category: 'Real Estate', type: 'Existing Holding' }), 'Real Estate');
});

test('parseFundSpec splits down payment and loan funding components', () => {
  assert.equal(parseFundSpec('No machine readable spec here'), null);
  const spec = parseFundSpec('2 BHK Flat • FundSpec:DP~5000000~Dheeraj Parents~Cash|LN~4500000~Dheeraj~loan_lic_home_loan~LIC Home Loan');
  assert.deepEqual(spec, {
    downPayment: { amount: 5000000, paidBy: 'Dheeraj Parents', source: 'Cash' },
    loan: { amount: 4500000, borrower: 'Dheeraj', loanId: 'loan_lic_home_loan', source: 'LIC Home Loan' }
  });
});

test('applyOperation is idempotent, cascades deletes, and records audit events', () => {
  const work = createInitialWork();
  const actor = { name: 'Dheeraj', email: 'saidheerajgummadi@gmail.com', login: 'gsaidheeraj' };

  const addOp = {
    opId: 'op_inc_1', kind: 'add', ledger: 'income', actor, at: '2026-12-27T10:00:00.000Z',
    entry: { date: '2026-12-01', owner: 'Dheeraj', source: 'Salary', description: 'Dec Salary', amount: 120000, notes: '' }
  };
  assert.equal(applyOperation(work, addOp).applied, true);
  assert.equal(work.income.length, 1);
  assert.equal(work.auditLog.length, 1);
  // Idempotent replay
  assert.equal(applyOperation(work, addOp).duplicate, true);
  assert.equal(work.income.length, 1);

  // Loan cascade delete
  const loanRes = applyOperation(work, {
    opId: 'op_loan_1', kind: 'add', ledger: 'loans', actor, at: '2026-12-27T10:01:00.000Z',
    entry: { id: 'loan_abc', name: 'Car Loan', direction: 'Taken', counterparty: 'SBI', owner: 'Dheeraj', principal: 500000, rate: 9, emi: 10000, startDate: '2026-12-01', tenure: 60 }
  });
  assert.equal(loanRes.applied, true);
  applyOperation(work, {
    opId: 'op_lp_1', kind: 'add', ledger: 'loanPayments', actor, at: '2026-12-27T10:02:00.000Z',
    entry: { date: '2026-12-15', loanId: 'loan_abc', loanName: 'Car Loan', amount: 10000, principal: 6500, interest: 3500, mode: 'UPI' }
  });
  assert.equal(work.loanPayments.length, 1);
  const delRes = applyOperation(work, {
    opId: 'op_del_loan_1', kind: 'delete', ledger: 'loans', targetId: 'loan_abc', actor, at: '2026-12-27T10:03:00.000Z'
  });
  assert.equal(delRes.applied, true);
  assert.equal(delRes.removedTargets.length, 2);
  assert.equal(work.loans.length, 0);
  assert.equal(work.loanPayments.length, 0);

  // Liability update preserves the entry id and merges omitted fields.
  const liaAdd = applyOperation(work, {
    opId: 'op_add_lia_1', kind: 'add', ledger: 'liabilities', actor, at: '2026-12-27T10:03:30.000Z',
    entry: { name: 'Home Loan', type: 'Home Loan', lender: 'SBI', owner: 'Dheeraj', outstanding: 3000000, asOf: '2026-12' }
  });
  assert.equal(liaAdd.applied, true);
  const liaId = work.liabilities[0].id;
  const liaUpdateOp = {
    opId: 'op_up_lia_1', kind: 'update', ledger: 'liabilities', targetId: liaId,
    entry: { outstanding: 3200000 }, actor, at: '2026-12-27T10:03:40.000Z'
  };
  const liaUpdate = applyOperation(work, liaUpdateOp);
  assert.equal(liaUpdate.applied, true);
  assert.equal(work.liabilities[0].id, liaId);
  assert.equal(work.liabilities[0].outstanding, 3200000);
  assert.equal(work.liabilities[0].name, 'Home Loan');
  assert.equal(work.auditLog.at(-1).action, 'Update Liability');
  assert.equal(applyOperation(work, liaUpdateOp).duplicate, true);

  // setLists
  const listRes = applyOperation(work, {
    opId: 'op_list_1', kind: 'setLists', actor, at: '2026-12-27T10:04:00.000Z',
    lists: { ...work.lists, incomeSources: [...DEFAULT_LISTS.incomeSources, 'Consulting'] }
  });
  assert.equal(listRes.applied, true);
  assert.ok(work.lists.incomeSources.includes('Consulting'));
});

test('access log sessions: start, heartbeat, finalize, stale sweep', () => {
  const work = createInitialWork();
  const s1 = ensureAccessSession(work, { sessionId: 'sess_123456', user: 'Dheeraj', email: 'd@example.com', now: '2026-12-27T10:00:00.000Z' });
  assert.equal(s1.created, true);
  const s2 = ensureAccessSession(work, { sessionId: 'sess_123456', user: 'Dheeraj', email: 'd@example.com', now: '2026-12-27T10:05:00.000Z' });
  assert.equal(s2.touched, true);
  assert.equal(s2.row.timeSpentMinutes, 5);
  const fin = finalizeAccessSession(work, { sessionId: 'sess_123456', endedAt: '2026-12-27T10:12:00.000Z', email: 'd@example.com' });
  assert.equal(fin.changed, true);
  assert.equal(fin.row.status, 'Ended');
  assert.equal(fin.row.timeSpentMinutes, 12);

  ensureAccessSession(work, { sessionId: 'sess_stale1', user: 'Lasya', email: 'l@example.com', now: '2026-12-27T09:00:00.000Z' });
  const swept = sweepStaleSessions(work, '2026-12-27T09:30:00.000Z');
  assert.equal(swept, 1);
  assert.equal(work.accessLog.find(r => r.sessionId === 'sess_stale1').status, 'Ended');
});

test('workbook round-trip encrypts stored cells, keeps logs plaintext, and decrypts on parse/download', async () => {
  const work = createInitialWork();
  const actor = { name: 'Dheeraj', email: 'saidheerajgummadi@gmail.com', login: 'gsaidheeraj' };
  applyOperation(work, {
    opId: 'op_1', kind: 'add', ledger: 'income', actor, at: '2026-12-27T10:00:00.000Z',
    entry: { date: '2026-12-01', owner: 'Dheeraj', source: 'Salary', description: 'Salary', amount: 150000, notes: '' }
  });
  applyOperation(work, {
    opId: 'op_2', kind: 'add', ledger: 'expenses', actor, at: '2026-12-27T10:01:00.000Z',
    entry: { date: '2026-12-02', tier: 'Need', category: 'Housing', item: 'Rent', owner: 'Dheeraj', amount: 30000, mode: 'UPI', notes: '' }
  });
  applyOperation(work, {
    opId: 'op_3', kind: 'add', ledger: 'investments', actor, at: '2026-12-27T10:02:00.000Z',
    entry: { date: '2026-12-03', asset: 'Nifty 50', platform: 'Zerodha', owner: 'Dheeraj', category: 'Mutual Funds', type: 'SIP', phase: 'Post-Marriage', invested: 40000, current: 45000, notes: '' }
  });
  applyOperation(work, {
    opId: 'op_4', kind: 'add', ledger: 'investments', actor, at: '2026-12-27T10:03:00.000Z',
    entry: { date: '2026-12-04', asset: 'HDFC Bank', platform: 'Zerodha', owner: 'Dheeraj', category: 'Indian Equities', type: 'Existing Holding', phase: 'Pre-Marriage', invested: 25000, current: 31000, notes: '' }
  });
  applyOperation(work, {
    opId: 'op_5', kind: 'add', ledger: 'investments', actor, at: '2026-12-27T10:04:00.000Z',
    entry: { date: '2026-12-05', asset: '2 BHK Flat', platform: 'Self', owner: 'Dheeraj', category: 'Real Estate', type: 'Buy', phase: 'Real Estate', invested: 9500000, current: 9500000, notes: '' }
  });

  const wb = buildWorkbook(ExcelJS, work);
  const dash = wb.getWorksheet('Dashboard');
  assert.equal(dash.getCell('A5').value.formula, 'SUM(Income!E2:E100000)');
  assert.equal(dash.getCell('A5').value.result, 150000);
  assert.equal(dash.getCell('C5').value.result, 30000);
  assert.equal(dash.getCell('A8').value.result, 120000);
  assert.ok(wb.getWorksheet('Pre-Marriage Assets'), 'Pre-Marriage Assets tab must be built');
  assert.ok(wb.getWorksheet('Post-Marriage Assets'), 'Post-Marriage Assets tab must be built');
  assert.ok(wb.getWorksheet('Real Estate Assets'), 'Real Estate Assets tab must be built');
  assert.equal(wb.getWorksheet('Investments'), undefined, 'legacy single Investments tab must not be built');
  assert.ok(
    dash.getCell('E5').value.formula.includes("'Pre-Marriage Assets'") &&
    dash.getCell('E5').value.formula.includes("'Post-Marriage Assets'") &&
    dash.getCell('E5').value.formula.includes("'Real Estate Assets'"),
    'Dashboard investment totals must reference all three asset tabs'
  );
  assert.ok(dash.getCell('E8').value.formula.includes("'Post-Marriage Assets'"), 'Post-marriage investment rate must reference the post tab');
  assert.equal(wb.getWorksheet('Pre-Marriage Assets').rowCount, 2, 'only the pre-marriage asset belongs in the pre tab');
  assert.equal(wb.getWorksheet('Post-Marriage Assets').rowCount, 2, 'only the post-marriage asset belongs in the post tab');
  assert.equal(wb.getWorksheet('Real Estate Assets').rowCount, 2, 'only the real estate asset belongs in the real estate tab');

  const buf = await buildWorkbookBuffer(ExcelJS, work);
  const storedWb = await loadRawWorkbook(buf);
  for (const ws of storedWb.worksheets) {
    const isLog = ['access log', 'audit log'].includes(ws.name.trim().toLowerCase());
    ws.eachRow({ includeEmpty: false }, row => {
      row.eachCell({ includeEmpty: false }, cell => {
        if (!isNonEmptyCellValue(cell.value)) return;
        if (isLog) {
          assert.equal(isEncryptedCellValue(cell.value), false, `${ws.name}!${cell.address} must stay plaintext`);
        } else {
          assert.ok(isEncryptedCellValue(cell.value), `${ws.name}!${cell.address} must be encrypted, got ${JSON.stringify(cell.value)}`);
        }
      });
    });
  }
  assert.equal(storedWb.getWorksheet('Audit Log').getCell('A1').value, 'Timestamp');
  assert.ok(String(storedWb.getWorksheet('Audit Log').getCell('G2').value).includes('Income'), 'Audit Log rows must stay readable');
  assert.equal(storedWb.getWorksheet('Access Log').getCell('A1').value, 'Session ID');
  assert.equal(storedWb.getWorksheet('Dashboard').getCell('A5').value.startsWith(ENCRYPTED_CELL_PREFIX), true);
  assert.equal(String(storedWb.getWorksheet('Income').getCell('D2').value).includes('Salary'), false, 'Stored data cells must not reveal plaintext');

  const parsed = await parseWorkbook(ExcelJS, buf);
  assert.ok(parsed.presentSheets.includes('Pre-Marriage Assets'));
  assert.ok(parsed.presentSheets.includes('Post-Marriage Assets'));
  assert.ok(parsed.presentSheets.includes('Real Estate Assets'));
  const round = parsedToWork(parsed, createInitialWork());
  assert.equal(round.income.length, 1);
  assert.equal(round.expenses.length, 1);
  assert.equal(round.investments.length, 3);
  assert.equal(round.investments.filter(r => investmentPhase(r) === 'Pre-Marriage').length, 1);
  assert.equal(round.investments.filter(r => investmentPhase(r) === 'Post-Marriage').length, 1);
  assert.equal(round.investments.filter(r => investmentPhase(r) === 'Real Estate').length, 1);
  assert.equal(round.auditLog.length, 5);
  assert.ok(round.auditLog.some(ev => ev.ledger === 'Pre-Marriage Assets'), 'pre-marriage audit entries should point at the pre tab');
  assert.ok(round.auditLog.some(ev => ev.ledger === 'Post-Marriage Assets'), 'post-marriage audit entries should point at the post tab');
  assert.ok(round.auditLog.some(ev => ev.ledger === 'Real Estate Assets'), 'real-estate audit entries should point at the real estate tab');
  assert.equal(round.liabilities.length, 0);
  const roundOverview = computeOverview(round);
  assert.equal(roundOverview.netCashflow, 120000);
  assert.equal(roundOverview.totalInvested, 9540000, 'Overview assets include Post-Marriage + Real Estate, not the Pre-Marriage mirror');
  assert.equal(roundOverview.portfolioValue, 9545000);
  assert.equal(roundOverview.realEstateInvested, 9500000);
  assert.equal(roundOverview.realEstateCount, 1);

  // Decoded download: plaintext cells, live Dashboard formulas, and both log tabs.
  const plainBuf = await buildWorkbookBuffer(ExcelJS, work, { encrypted: false });
  const plainWb = await loadRawWorkbook(plainBuf);
  assert.equal(plainWb.getWorksheet('Dashboard').getCell('A5').value.formula, 'SUM(Income!E2:E100000)');
  assert.equal(plainWb.getWorksheet('Income').getCell('D2').value, 'Salary');
  assert.equal(plainWb.getWorksheet('Pre-Marriage Assets').getCell('B2').value, 'HDFC Bank');
  assert.equal(plainWb.getWorksheet('Audit Log').getCell('A1').value, 'Timestamp');
  assert.ok(plainWb.getWorksheet('Audit Log').rowCount >= 2, 'Decoded download must include Audit Log rows');
  assert.equal(plainWb.getWorksheet('Access Log').getCell('A1').value, 'Session ID');
  const plainParsed = await parseWorkbook(ExcelJS, plainBuf);
  assert.equal(plainParsed.ledgers.income.length, 1);
  assert.equal(plainParsed.auditLog.length, 5);
});

test('Dashboard summary excludes marriage expenses just like the Overview tab', async () => {
  const work = createInitialWork();
  const actor = { name: 'Dheeraj', email: 'saidheerajgummadi@gmail.com', login: 'gsaidheeraj' };
  applyOperation(work, {
    opId: 'op_inc_ov', kind: 'add', ledger: 'income', actor, at: '2026-12-27T10:00:00.000Z',
    entry: { date: '2026-12-01', owner: 'Dheeraj', source: 'Salary', description: 'Salary', amount: 100000, notes: '' }
  });
  applyOperation(work, {
    opId: 'op_exp_ov', kind: 'add', ledger: 'expenses', actor, at: '2026-12-27T10:01:00.000Z',
    entry: { date: '2026-12-02', tier: 'Need', category: 'Housing', item: 'Rent', owner: 'Dheeraj', amount: 25000, mode: 'UPI', notes: '' }
  });
  applyOperation(work, {
    opId: 'op_mar_ov', kind: 'add', ledger: 'marriageExpenses', actor, at: '2026-12-27T10:02:00.000Z',
    entry: {
      date: '2026-12-03', whoseExpense: 'Shared', event: 'Wedding', type: 'Venue',
      description: 'Venue', paidBy: 'Dheeraj', amount: 60000, dheerajShare: 30000, lasyaShare: 30000, notes: ''
    }
  });
  const wb = buildWorkbook(ExcelJS, work);
  const dash = wb.getWorksheet('Dashboard');
  assert.equal(dash.getCell('C5').value.formula, 'SUM(Expenses!F2:F100000)');
  assert.equal(dash.getCell('C5').value.result, 25000);
  assert.equal(dash.getCell('A8').value.result, 75000);
  assert.equal(dash.getCell('C8').value.result, 0.75);
});

test('data/wealth-tracker.xlsx has encrypted data cells, plaintext logs, and carries the seeded house loan', async () => {
  const bytes = fs.readFileSync('data/wealth-tracker.xlsx');
  const wb = await loadRawWorkbook(bytes);
  const dash = wb.getWorksheet('Dashboard');
  assert.ok(dash, 'Dashboard sheet must exist');
  assert.ok(isEncryptedCellValue(dash.getCell('A5').value), 'Stored Dashboard cells must be encrypted tokens, not plaintext formulas');
  for (const ws of wb.worksheets) {
    const isLog = ['access log', 'audit log'].includes(ws.name.trim().toLowerCase());
    ws.eachRow({ includeEmpty: false }, row => {
      row.eachCell({ includeEmpty: false }, cell => {
        if (!isNonEmptyCellValue(cell.value)) return;
        if (isLog) {
          assert.equal(isEncryptedCellValue(cell.value), false, `${ws.name}!${cell.address} must stay plaintext`);
        } else {
          assert.ok(isEncryptedCellValue(cell.value), `${ws.name}!${cell.address} must be encrypted`);
        }
      });
    });
  }
  const rawAudit = wb.getWorksheet('Audit Log');
  assert.equal(rawAudit.getCell('A1').value, 'Timestamp', 'Audit Log header must stay readable');
  assert.ok(rawAudit.rowCount > 1, 'Audit Log rows must be present and readable');
  assert.ok(String(rawAudit.getColumn(7).values.join(' ')).includes('Gold & Commodities'), 'Audit Log descriptions must stay plaintext');
  const rawAccess = wb.getWorksheet('Access Log');
  assert.equal(rawAccess.getCell('A1').value, 'Session ID', 'Access Log header must stay readable');
  assert.ok(rawAccess.rowCount >= 1, 'Access Log sheet must be present');

  const parsed = await parseWorkbook(ExcelJS, bytes);
  assert.ok(wb.getWorksheet('Pre-Marriage Assets'), 'seeded workbook must have Pre-Marriage Assets tab');
  assert.ok(wb.getWorksheet('Post-Marriage Assets'), 'seeded workbook must have Post-Marriage Assets tab');
  assert.ok(wb.getWorksheet('Real Estate Assets'), 'seeded workbook must have Real Estate Assets tab');
  assert.equal(wb.getWorksheet('Investments'), undefined, 'seeded workbook must not have the old single Investments tab');
  assert.ok(parsed.presentSheets.includes('Income'));
  assert.ok(parsed.presentSheets.includes('Pre-Marriage Assets'));
  assert.ok(parsed.presentSheets.includes('Post-Marriage Assets'));
  assert.ok(parsed.presentSheets.includes('Real Estate Assets'));
  assert.ok(parsed.presentSheets.includes('Liabilities'));
  assert.ok(parsed.presentSheets.includes('Audit Log'));
  assert.ok(parsed.presentSheets.includes('Access Log'));
  const work = parsedToWork(parsed);
  assert.equal(work.investments.filter(r => investmentPhase(r) === 'Pre-Marriage').length, 171);
  assert.equal(work.investments.filter(r => investmentPhase(r) === 'Post-Marriage').length, 172);
  assert.equal(work.investments.filter(r => investmentPhase(r) === 'Real Estate').length, 1);
  assert.equal(work.liabilities.length, 0);
  const houseLoan = work.loans.find(l => l.id === 'loan_lic_home_loan');
  assert.ok(houseLoan, 'LIC house loan must be seeded in the Loans ledger');
  assert.equal(houseLoan.direction, 'Taken');
  const flat = work.investments.find(r => r.id === 'inv_flat_2bhk');
  assert.ok(flat, '2 BHK flat must be seeded in the Investments ledger');
  assert.equal(flat.phase, 'Real Estate', 'Real Estate / 2 BHK flat must live in the separate Real Estate row/tab');
  assert.equal(work.investments.filter(r => r.category === 'Real Estate').length, 1, 'Real Estate category must not remain under Pre/Post-Marriage');
  assert.equal(flat.invested, 9500000);
  assert.equal(flat.current, 9500000);
  const flatSpec = parseFundSpec(flat.notes);
  assert.deepEqual(flatSpec, {
    downPayment: { amount: 5000000, paidBy: 'Dheeraj Parents', source: 'Cash' },
    loan: { amount: 4500000, borrower: 'Dheeraj', loanId: 'loan_lic_home_loan', source: 'LIC Home Loan' }
  });
  assert.equal(flatSpec.downPayment.amount + flatSpec.loan.amount, flat.invested);
  const gold = work.investments.find(r => /gold biscuits/i.test(r.asset || ''));
  assert.ok(gold, '500 gm 24K gold biscuits must be seeded under Post-Marriage');
  assert.equal(gold.phase, 'Post-Marriage');
  assert.equal(gold.owner, 'Lasya');
  assert.equal(gold.category, 'Gold & Commodities');
  assert.equal(gold.current, 6297500);
  const dheerajGold = work.investments.filter(r => /50 gm Gold Chain & Bracelet/i.test(r.asset || ''));
  assert.deepEqual(
    dheerajGold.map(r => r.phase).sort(),
    ['Post-Marriage', 'Pre-Marriage'],
    'Dheeraj 50 gm Gold Chain & Bracelet must exist in both Pre-Marriage and Post-Marriage'
  );
  for (const row of dheerajGold) {
    assert.equal(row.owner, 'Dheeraj');
    assert.equal(row.category, 'Gold & Commodities');
    assert.equal(row.invested, 566399);
    assert.equal(row.current, 566399);
    assert.ok(/50 gm total/i.test(row.notes || ''), 'Gold notes must record the 50 gm total weight');
  }
  // 2 yearly totals (FY 2023-24, FY 2024-25) + 12 monthly EMIs (FY 2025-26) + 23 FY 2026-27 rows (9 EMIs + 14 prepayments)
  assert.equal(work.loanPayments.length, 37);
  const fy2526 = work.loanPayments.filter(p => fyForDate(p.date) === '2025-26');
  assert.equal(fy2526.length, 12, 'FY 2025-26 should have 12 monthly EMI payments');
  assert.equal(round2(fy2526.reduce((s, p) => s + p.amount, 0)), 447972);
  const fy2627 = work.loanPayments.filter(p => fyForDate(p.date) === '2026-27');
  assert.equal(fy2627.length, 23, 'FY 2026-27 should have 9 EMIs + 14 part-prepayments');
  assert.equal(round2(fy2627.reduce((s, p) => s + p.amount, 0)), 1985979);
  const postRows = work.investments.filter(r => investmentPhase(r) === 'Post-Marriage' && r.date === '2027-03-01');
  assert.ok(postRows.length >= 30, `expected post-marriage mirror rows dated 2027-03-01, got ${postRows.length}`);

  // Decoding the stored workbook produces a plaintext download with live formula
  // Dashboard plus Audit Log and Access Log tabs intact.
  const plainBuf = await buildWorkbookBuffer(ExcelJS, work, { encrypted: false });
  const plainWb = await loadRawWorkbook(plainBuf);
  assert.equal(plainWb.getWorksheet('Dashboard').getCell('A5').value.formula, 'SUM(Income!E2:E100000)');
  assert.ok(plainWb.getWorksheet('Pre-Marriage Assets').getCell('B2').value === '50 gm Gold Chain & Bracelet');
  assert.equal(plainWb.getWorksheet('Audit Log').rowCount, rawAudit.rowCount);
  assert.equal(plainWb.getWorksheet('Access Log').rowCount, rawAccess.rowCount);
  const plainParsed = await parseWorkbook(ExcelJS, plainBuf);
  assert.equal(plainParsed.ledgers.investments.length, work.investments.length);
  assert.equal(plainParsed.auditLog.length, work.auditLog.length);
  assert.equal(plainParsed.accessLog.length, work.accessLog.length);
});

test('legacy import preserves existing liabilities when the file has none', async () => {
  const legacyBuf = fs.readFileSync('tests/fixtures/legacy-export.xlsx');
  const parsed = await parseWorkbook(ExcelJS, legacyBuf);
  const base = createInitialWork();
  applyOperation(base, {
    opId: 'op_seed_lia', kind: 'add', ledger: 'liabilities', actor: { name: 'Dheeraj' }, at: '2026-12-27T11:00:00.000Z',
    entry: { name: 'Home Loan', type: 'Home Loan', owner: 'Dheeraj', outstanding: 1000000, asOf: '2026-12' }
  });
  const importData = buildImportData(parsed, base);
  assert.equal(importData.liabilities, undefined);
  applyOperation(base, { opId: 'op_imp_1', kind: 'import', data: importData, actor: { name: 'Dheeraj' }, at: '2026-12-27T12:00:00.000Z' });
  assert.ok(base.income.length > 0);
  assert.equal(base.liabilities.length, 1);
  assert.equal(base.liabilities[0].name, 'Home Loan');
  await assert.rejects(() => parseWorkbook(ExcelJS, Buffer.from('not-a-zip')), InvalidWorkbookError);
});

test('github client base64 helpers and conflict detection', () => {
  const sample = new Uint8Array([0, 1, 2, 250, 251, 255]);
  const b64 = bytesToBase64(sample);
  assert.deepEqual(base64ToBytes(b64), sample);
  assert.equal(isConflictError({ status: 409 }), true);
  assert.equal(isConflictError({ status: 422 }), true);
  assert.equal(isConflictError({ status: 404 }), false);

  const client = new GitHubClient({
    token: 'test-token',
    fetchImpl: async (url, init) => {
      assert.equal(init.headers.Authorization, 'Bearer test-token');
      return new Response(JSON.stringify({ login: 'gsaidheeraj', name: 'Dheeraj', email: '' }), { status: 200 });
    }
  });
  return client.getUser().then(u => assert.equal(u.login, 'gsaidheeraj'));
});

test('access keys identify key holders without any email dependency', async () => {
  assert.deepEqual(await identifyAccessKey('DL-5A30D5-39970D-4D48F1'), { name: 'Lasya', admin: false });
  assert.deepEqual(await identifyAccessKey('  dl-5a30d5-39970d-4d48f1  '), { name: 'Lasya', admin: false });
  assert.deepEqual(await identifyAccessKey('WT-ADMIN-B28F-FE63-950F'), { name: 'Admin', admin: true });
  assert.equal(await identifyAccessKey('DL-WRONG-KEY'), null);
  assert.equal(await identifyAccessKey(''), null);
});

test('secrets env loader reads .env and lets process env override', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'wt-env-'));
  try {
    fs.writeFileSync(path.join(dir, '.env'), [
      '# comment',
      'WEALTH_TRACKER_PAT=github_pat_from_file',
      'WEALTH_TRACKER_REPO=owner/repo',
      'WEALTH_TRACKER_BRANCH=dev',
      'WEALTH_TRACKER_WORKBOOK_PATH=data/book.xlsx'
    ].join('\n'));
    const parsed = parseEnvText('export A="hello world"\nB=plain\n');
    assert.deepEqual(parsed, { A: 'hello world', B: 'plain' });

    const fromFile = readGitHubSecrets(dir, { env: {} });
    assert.equal(fromFile.token, 'github_pat_from_file');
    assert.equal(fromFile.repo, 'owner/repo');
    assert.equal(fromFile.branch, 'dev');
    assert.equal(fromFile.path, 'data/book.xlsx');

    const overridden = readGitHubSecrets(dir, { env: { WEALTH_TRACKER_PAT: 'env_token_wins' } });
    assert.equal(overridden.token, 'env_token_wins');

    const reservedIgnored = readGitHubSecrets(dir, { env: { GITHUB_TOKEN: 'reserved_prefix_ignored' } });
    assert.equal(reservedIgnored.token, 'github_pat_from_file', 'GITHUB_* secret names must not be read');
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('static runtime config build uses deployment env and keeps checked-in placeholder token-free', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'wt-static-config-'));
  try {
    const outFile = path.join(dir, '_site', 'assets', 'js', 'runtime-config.js');
    const built = writeStaticRuntimeConfig({
      rootDir: dir,
      outFile,
      env: {
        WEALTH_TRACKER_PAT: 'github_pat_deploy_secret',
        WEALTH_TRACKER_REPO: 'owner/repo',
        WEALTH_TRACKER_BRANCH: 'main',
        WEALTH_TRACKER_WORKBOOK_PATH: 'data/wealth-tracker.xlsx'
      }
    });
    assert.equal(built.enabled, true);
    const generated = fs.readFileSync(outFile, 'utf8');
    assert.match(generated, /window\.__WEALTH_TRACKER_RUNTIME_CONFIG__ = /);
    assert.ok(generated.includes('github_pat_deploy_secret'));
    assert.ok(generated.includes('owner/repo'));

    const disabled = writeStaticRuntimeConfig({ rootDir: dir, outFile, env: {} });
    assert.equal(disabled.enabled, false);
    assert.match(fs.readFileSync(outFile, 'utf8'), /"enabled":false/);

    const placeholder = fs.readFileSync(new URL('../assets/js/runtime-config.js', import.meta.url), 'utf8');
    assert.equal(placeholder.includes('github_pat_'), false, 'checked-in runtime-config.js must stay a token-free placeholder');
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('dev server keeps env token server-side, blocks .env, and proxies GitHub', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'wt-serve-'));
  let seenAuth = '';
  let seenPath = '';
  const fakeGitHub = http.createServer((req, res) => {
    seenAuth = req.headers.authorization || '';
    seenPath = req.url || '';
    res.writeHead(200, { 'Content-Type': 'application/json' });
    res.end(JSON.stringify({ login: 'envuser', path: req.url }));
  });
  await new Promise(resolve => fakeGitHub.listen(0, '127.0.0.1', resolve));
  const fakeOrigin = `http://127.0.0.1:${fakeGitHub.address().port}`;
  let server;
  try {
    fs.writeFileSync(path.join(dir, '.env'), [
      'WEALTH_TRACKER_PAT=github_pat_server_only_secret',
      'WEALTH_TRACKER_REPO=owner/repo',
      'WEALTH_TRACKER_BRANCH=main',
      'WEALTH_TRACKER_WORKBOOK_PATH=data/wealth-tracker.xlsx'
    ].join('\n'));
    fs.writeFileSync(path.join(dir, 'index.html'), '<!doctype html><title>test</title>');
    server = await startServer({ port: 0, quiet: true, root: dir, githubApiOrigin: fakeOrigin });

    const cfgRes = await fetch(server.url + 'api/app-config');
    assert.equal(cfgRes.status, 200);
    const cfgText = await cfgRes.text();
    assert.equal(cfgText.includes('github_pat_server_only_secret'), false, 'app-config must never expose the token');
    const cfg = JSON.parse(cfgText);
    assert.equal(cfg.github.enabled, true);
    assert.equal(cfg.github.repo, 'owner/repo');
    assert.equal(cfg.github.via, 'env');

    assert.equal((await fetch(server.url + '.env')).status, 403, '.env must not be served');
    assert.equal((await fetch(server.url + 'secrets.env')).status, 403);
    assert.equal((await fetch(server.url + '.env.local')).status, 403);

    const proxyRes = await fetch(server.url + 'api/github/user?x=1');
    assert.equal(proxyRes.status, 200);
    const proxyBody = await proxyRes.json();
    assert.equal(proxyBody.login, 'envuser');
    assert.equal(seenPath, '/user?x=1');
    assert.equal(seenAuth, 'Bearer github_pat_server_only_secret');
  } finally {
    if (server) await server.close();
    await new Promise(resolve => fakeGitHub.close(resolve));
    fs.rmSync(dir, { recursive: true, force: true });
  }
});


test('savings spec round-trips vehicle/amount line items', () => {
  const spec = formatSavingsSpec([
    { vehicle: 'Savings / Current Account', amount: 200000 },
    { vehicle: 'Fixed Deposit (FD)', amount: 300000.5 },
    { vehicle: '', amount: 0 }
  ]);
  assert.equal(spec, 'SaveSpec:Savings / Current Account~200000|Fixed Deposit (FD)~300000.5');
  const items = parseSavingsSpec(spec);
  assert.equal(items.length, 2);
  assert.equal(items[0].vehicle, 'Savings / Current Account');
  assert.equal(items[1].amount, 300000.5);
  assert.deepEqual(parseSavingsSpec('no spec here'), []);
  assert.deepEqual(parseSavingsSpec(''), []);
});

test('futurePlans ledger round-trips through the workbook', async () => {
  const work = createInitialWork();
  const res = applyOperation(work, {
    opId: 'op_plan_test', kind: 'add', ledger: 'futurePlans',
    actor: { name: 'Dheeraj', email: 'saidheerajgummadi@gmail.com' }, at: '2026-12-28T00:00:00.000Z',
    entry: {
      name: 'Child Education', owner: 'Joint', budget: 1000000, saved: 500000,
      monthlySavings: 25000, savingsStart: '2027-01',
      targetDate: '2030-06-01',
      savings: formatSavingsSpec([{ vehicle: 'Mutual Fund', amount: 500000 }]),
      notes: 'test plan'
    }
  });
  assert.equal(res.applied, true);
  assert.ok(work.futurePlans[0].id.startsWith('plan_'));

  const buf = await buildWorkbookBuffer(ExcelJS, work);
  const parsed = await parseWorkbook(ExcelJS, buf);
  assert.ok(parsed.presentSheets.includes('Future Plans'), 'workbook must include Future Plans tab');
  const back = parsedToWork(parsed, createInitialWork());
  const plan = back.futurePlans[0];
  assert.equal(plan.name, 'Child Education');
  assert.equal(plan.budget, 1000000);
  assert.equal(plan.saved, 500000);
  assert.equal(plan.monthlySavings, 25000);
  assert.equal(plan.savingsStart, '2027-01');
  assert.equal(plan.targetDate, '2030-06-01');
  assert.equal(parseSavingsSpec(plan.savings)[0].vehicle, 'Mutual Fund');
  assert.ok(back.lists.savingsVehicles.includes('Fixed Deposit (FD)'));
});

test('FIRE plan computes corpus, SIP and SWP schedule', () => {
  const plan = computeFirePlan({
    currentYear: 2026, monthlyExpense: 50000, inflationPct: 6,
    retirementYear: 2050, endYear: 2090,
    otherMonthlyIncome: 0, preRetPct: 11, postRetPct: 8.5
  });
  assert.equal(plan.yearsToRetire, 24);
  assert.equal(plan.retirementYears, 40);
  assert.ok(plan.expenseAtRetireMonthly > 200000, 'expense should inflate ~4x in 24y at 6%');
  assert.ok(plan.corpusNeeded > 4e7 && plan.corpusNeeded < 8e7, `corpus should be in the ~5-6 Cr range, got ${plan.corpusNeeded}`);
  assert.ok(plan.sipNeeded > 0);
  assert.equal(plan.swpSchedule.length, 40);
  assert.equal(plan.swpSchedule[0].year, 2050);
  // SWP grows each year with inflation
  assert.ok(plan.swpSchedule[1].annual > plan.swpSchedule[0].annual);
  // Corpus must be the exact mirror of the monthly SWP schedule: it starts at
  // corpusNeeded, never goes negative, and depletes to zero at the end.
  assert.ok(Math.abs(plan.swpSchedule[0].corpusStart - plan.corpusNeeded) < 0.01);
  assert.ok(plan.swpSchedule.every(r => r.corpusLeft >= -0.01), 'SWP schedule must never become negative');
  const fireLast = plan.swpSchedule[plan.swpSchedule.length - 1];
  assert.ok(Math.abs(fireLast.corpusLeft) < 0.01, `Final corpus should be ~0, got ${fireLast.corpusLeft}`);
  // When SWP return (8.5%) > inflation (6%), the corpus can rise in early years
  // even though the plan still depletes to zero by the end.
  assert.ok(plan.swpSchedule[0].corpusLeft > plan.swpSchedule[0].corpusStart);

  // Other retirement income reduces the corpus needed
  const withRent = computeFirePlan({
    currentYear: 2026, monthlyExpense: 50000, inflationPct: 6,
    retirementYear: 2050, endYear: 2090,
    otherMonthlyIncome: 20000, preRetPct: 11, postRetPct: 8.5
  });
  assert.ok(withRent.corpusNeeded < plan.corpusNeeded);

  // Higher post-retirement return => smaller corpus
  const aggressive = computeFirePlan({
    currentYear: 2026, monthlyExpense: 50000, inflationPct: 6,
    retirementYear: 2050, endYear: 2090,
    otherMonthlyIncome: 0, preRetPct: 11, postRetPct: 10
  });
  assert.ok(aggressive.corpusNeeded < plan.corpusNeeded);

  // SIP solver sanity: zero target => 0
  assert.equal(requiredMonthlySip({ target: 0, years: 10, annualReturn: 0.11, growth: 0.06 }), 0);
  assert.ok(formatINRCr(5.9e7).includes('Cr'));
});

test('CorpusIQ multi-asset suggestion plan: FD term deposits, PPF glide, 2050 cutoff and merged SWP', () => {
  // FD: 3-year deposits. The rate holds for 3 years, then drops by 3 x bps at
  // each renewal until the floor is reached.
  assert.deepEqual(
    [1, 2, 3, 4, 5, 6, 7, 10].map(y => corpusIqAnnualRate(y, 6.75, 4.0, 'step3', 12).toFixed(2)),
    ['6.75', '6.75', '6.75', '6.39', '6.39', '6.39', '6.03', '5.67']
  );
  assert.equal(corpusIqAnnualRate(100, 6.75, 4.0, 'step3', 12), 4.0);
  // PPF: historical glide continues yearly, floored.
  assert.equal(corpusIqAnnualRate(1, 7.1, 4.5, 'linear', 10), 7.1);
  assert.ok(Math.abs(corpusIqAnnualRate(11, 7.1, 4.5, 'linear', 10) - 6.1) < 1e-9);
  assert.equal(corpusIqAnnualRate(80, 7.1, 4.5, 'linear', 10), 4.5);

  // Editable MF CAGRs override the preset's expected CAGRs while preset weights
  // stay intact.
  const customCats = corpusIqMfPresetCategories('conservative', [{ id: 'large_cap', cagr: 8 }]);
  assert.equal(customCats.find(c => c.id === 'large_cap').cagr, 8);
  assert.equal(customCats.find(c => c.id === 'large_cap').weight, 25);
  assert.ok(corpusIqMfCagr(customCats) < corpusIqMfCagr(corpusIqMfPresetCategories('conservative')));

  const baseOpts = {
    currentYear: 2026, retirementYear: 2050, endYear: 2090,
    monthlyExpense: 50000, otherMonthlyIncome: 0, inflationPct: 6, stepUpPct: 6,
    monthlySip: 100000, allocation: CORPUSIQ_ALLOCATION_PRESETS.balanced,
    mfAnnualRate: 11.5, goldAnnualRate: 9.5, reitAnnualRate: 9.0,
    ppf: { mode: 'linear', start: 7.1, floor: 4.5, bps: 10 },
    fd: { mode: 'step3', start: 6.75, floor: 4.0, bps: 12, taxSlab: 30 },
    withdrawalMode: 'pro-rata'
  };
  const plan = simulateCorpusIqPlan(baseOpts);
  assert.equal(plan.rows.length, 64, '2026 through 2089 inclusive (2090 live-till boundary)');
  assert.equal(plan.accumulationRows.length, 24);
  assert.equal(plan.retirementRows.length, 40);
  assert.equal(plan.rows[0].year, 2026);
  assert.equal(plan.rows[plan.rows.length - 1].year, 2089);
  assert.equal(plan.accumulationRows[plan.accumulationRows.length - 1].year, 2049);
  assert.equal(plan.retirementRows[0].year, 2050);
  assert.ok(plan.accumulationRows.every(r => r.sipMonthly > 0 && r.swpMonthly === 0));
  assert.ok(plan.retirementRows.every(r => r.sipMonthly === 0
    && Object.values(r.sipByAsset).every(v => v === 0)
    && r.swpMonthly > 0));
  assert.ok(plan.rows.every(r => Object.values(r.balances).every(v => v >= -1e-6)));
  assert.ok(plan.rows.every(r => r.totalCorpus >= -1e-6));

  // FD post-tax rate path: 6.75% gross / 4.725% net in years 1-3, 6.39% gross
  // in years 4-6 after the first renewal.
  assert.ok(Math.abs(plan.accumulationRows[0].fdGrossRatePct - 6.75) < 1e-9);
  assert.ok(Math.abs(plan.accumulationRows[0].fdNetRatePct - 4.725) < 1e-9);
  assert.ok(Math.abs(plan.accumulationRows[3].fdGrossRatePct - 6.39) < 1e-9);
  assert.ok(Math.abs(plan.accumulationRows[3].fdNetRatePct - 4.473) < 1e-9);
  // FD is a lump-sum term deposit, not a monthly SIP: the monthly FD set-aside
  // (15% of 1L) is pooled and booked once as 12x that amount at the start of
  // the year. Year 1 grows at the locked 4.725% net rate for the full year.
  assert.ok(Math.abs(plan.accumulationRows[0].fdMonthlySetAside - 15000) < 1e-6);
  assert.ok(Math.abs(plan.accumulationRows[0].fdDepositThisYear - 180000) < 1e-6);
  assert.equal(plan.accumulationRows[0].fdTenureYears, 3);
  assert.equal(plan.accumulationRows[0].fdActiveDeposits, 1);
  assert.equal(plan.accumulationRows[1].fdActiveDeposits, 2);
  assert.ok(Math.abs(plan.accumulationRows[0].balances.fd - 180000 * 1.04725) < 1e-4);
  assert.ok(Math.abs(plan.accumulationRows[1].fdDepositThisYear - 180000 * 1.06) < 1e-4);
  assert.ok(Math.abs(plan.accumulationRows[3].fdWeightedNetRatePct - 4.725) > 1e-4,
    'A renewed FD lot should move to the current stepped-down rate while newer lots keep their locked rate');
  // PPF yearly rate path follows the glide during redemption too.
  assert.ok(Math.abs(plan.retirementRows[0].ppfRatePct - 4.7) < 1e-9);

  // FD-only cadence check: each year books one annual lump sum at the start of
  // the year and compounds it; balances are not built by monthly FD additions.
  const fdOnlyOpts = {
    currentYear: 2026, retirementYear: 2029, endYear: 2029,
    monthlyExpense: 0, stepUpPct: 0,
    sip: { mf: 0, fd: 10000, ppf: 0, gold: 0, reit: 0 },
    fd: { mode: 'step3', termYears: 3, start: 6.75, floor: 4.0, bps: 12, taxSlab: 30 }
  };
  const fdOnly = simulateCorpusIqPlan(fdOnlyOpts);
  const fdOnlyYear1 = fdOnly.accumulationRows[0];
  const fdOnlyYear2 = fdOnly.accumulationRows[1];
  assert.equal(fdOnlyYear1.fdDepositThisYear, 120000);
  assert.equal(fdOnlyYear1.fdActiveDeposits, 1);
  assert.ok(Math.abs(fdOnlyYear1.totalCorpus - 120000 * 1.04725) < 1e-4);
  assert.equal(fdOnlyYear2.fdActiveDeposits, 2);
  assert.ok(Math.abs(fdOnlyYear2.openingBalance - fdOnlyYear1.totalCorpus) < 1e-6);
  assert.ok(Math.abs(fdOnlyYear2.totalCorpus - (fdOnlyYear1.totalCorpus + 120000) * 1.04725) < 1e-4);
  assert.equal(fdOnly.retirementRows[0].fdDepositThisYear, 0);

  // 5-year tenure holds the FD rate for 5 years and steps down at the first
  // 5-year renewal (12 bps/yr glide x 5 = 60 bps at renewal).
  const fdFiveYear = simulateCorpusIqPlan({
    ...baseOpts,
    fd: { ...baseOpts.fd, mode: 'step5', termYears: 5 }
  });
  assert.equal(fdFiveYear.fdTermYears, 5);
  assert.ok(Math.abs(fdFiveYear.accumulationRows[4].fdGrossRatePct - 6.75) < 1e-9);
  assert.ok(Math.abs(fdFiveYear.accumulationRows[5].fdGrossRatePct - 6.15) < 1e-9);
  assert.ok(Math.abs(fdFiveYear.accumulationRows[5].fdNetRatePct - 4.305) < 1e-9);

  // Multi-source withdrawal merges sources and never withdraws more than the
  // target SWP or the available balance.
  for (const row of plan.retirementRows) {
    const bySource = Object.values(row.withdrawalByAsset).reduce((a, b) => a + b, 0);
    assert.ok(Math.abs(bySource - row.withdrawnThisYear) < 0.01);
    assert.ok(row.withdrawnThisYear <= row.swpAnnual + 0.01);
    assert.ok(row.shortfall >= -1e-6);
  }
  // Pro-rata touches every source while all balances are healthy.
  assert.ok(Object.values(plan.retirementRows[0].withdrawalByAsset).every(v => v > 0));

  // Waterfall spends FD first, so equity is untouched while FD covers the SWP.
  const waterfall = simulateCorpusIqPlan({ ...baseOpts, withdrawalMode: 'waterfall' });
  assert.ok(waterfall.retirementRows[0].withdrawalByAsset.fd > 0);
  assert.equal(waterfall.retirementRows[0].withdrawalByAsset.mf, 0);
  assert.equal(waterfall.retirementRows[0].withdrawnThisYear <= waterfall.retirementRows[0].swpAnnual + 0.01, true);

  // Sleeve-path exact SIP solves the merged plan to ~₹0 with no shortfall.
  const exact = solveCorpusIqPlanSip(baseOpts);

  // Optional yearly SIP step-up: 0% holds the monthly SIP flat; 6% grows it.
  assert.ok(Math.abs(plan.accumulationRows[1].sipMonthly - 100000 * 1.06) < 1e-6);
  const flatPlan = simulateCorpusIqPlan({ ...baseOpts, stepUpPct: 0 });
  assert.ok(flatPlan.accumulationRows.every(r => Math.abs(r.sipMonthly - 100000) < 1e-6));
  const flatExact = solveCorpusIqPlanSip({ ...baseOpts, stepUpPct: 0 });
  assert.ok(flatExact.monthlySip > exact.monthlySip, 'Flat SIP needs a larger Year-1 amount than a stepping-up SIP');
  assert.ok(flatExact.plan.totalShortfall <= 1e-3);
  assert.ok(flatExact.plan.accumulationRows.every(r => Math.abs(r.sipMonthly - flatExact.monthlySip) < 1e-6));

  // Editable CAGR assumptions feed directly into the projection.
  const lowerMf = simulateCorpusIqPlan({ ...baseOpts, mfAnnualRate: 6 });
  assert.ok(lowerMf.retirementCorpus < plan.retirementCorpus);
  const lowerGold = simulateCorpusIqPlan({ ...baseOpts, goldAnnualRate: 4 });
  assert.ok(lowerGold.retirementCorpus < plan.retirementCorpus);

  assert.ok(exact.monthlySip > 0);
  assert.ok(exact.plan.totalShortfall <= 1e-3, `exact plan shortfall should be ~0, got ${exact.plan.totalShortfall}`);
  assert.ok(Math.abs(exact.plan.finalBalance) < 1, `exact plan should end at ~₹0, got ${exact.plan.finalBalance}`);
  assert.ok(exact.monthlySip < 100000, 'exact SIP should be below the overfunded test SIP');
  const exactWaterfall = solveCorpusIqPlanSip({ ...baseOpts, withdrawalMode: 'waterfall' });
  assert.ok(exactWaterfall.monthlySip > 0 && exactWaterfall.plan.totalShortfall <= 1e-3);
  assert.ok(exactWaterfall.monthlySip !== exact.monthlySip, 'withdrawal merger policy should affect the required SIP');
});

