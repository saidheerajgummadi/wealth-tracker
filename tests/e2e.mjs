#!/usr/bin/env node
// End-to-end Playwright test against the real index.html app:
// 1. Verifies file:// double-click works (no ES module CORS error, buttons click cleanly).
// 2. Verifies the access-key gate blocks wrong keys and allows any valid access key.
// 3. Verifies any valid GitHub token syncs without email verification and that
//    all tabs, forms, split calculator, portfolio, cascading deletes, Categories
//    & Lists updates, and live GitHub Excel PUT commits work.
// 4. Verifies Lock signs out cleanly back to the access-key gate.

import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { chromium } from 'playwright-core';
import ExcelJS from 'exceljs';
import { startServer } from '../scripts/serve.mjs';
import { writeStaticRuntimeConfig } from '../scripts/build-static-config.mjs';
import { parseWorkbook, ENCRYPTED_CELL_PREFIX } from '../assets/js/workbook.js';

const CANDIDATE_BROWSERS = [
  process.env.CHROME_PATH,
  'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
  'C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe',
  'C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe',
  'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
  '/usr/bin/google-chrome',
  '/usr/bin/chromium',
  '/usr/bin/chromium-browser'
].filter(Boolean);

const executablePath = CANDIDATE_BROWSERS.find(p => fs.existsSync(p));
if (!executablePath) {
  console.error('No Chrome/Chromium/Edge binary found for E2E test.');
  process.exit(1);
}

const server = await startServer({ port: 0, quiet: true, loadSecrets: false });
const browser = await chromium.launch({ executablePath, headless: true });

const fixtureBytes = new Uint8Array(fs.readFileSync('data/wealth-tracker.xlsx'));

try {
  // 1) Verify opening index.html directly via file:// works (classic app.bundle.js!)
  {
    const fileCtx = await browser.newContext({ viewport: { width: 1280, height: 900 } });
    const filePage = await fileCtx.newPage();
    const fileErrors = [];
    filePage.on('pageerror', err => fileErrors.push(`pageerror: ${err.message}`));
    const fileUrl = 'file:///' + path.resolve('index.html').replace(/\\/g, '/');
    await filePage.goto(fileUrl, { waitUntil: 'load' });
    assert.ok(await filePage.isVisible('#auth-gate'), 'auth-gate should be visible on file://');
    assert.ok(!(await filePage.isVisible('#app-header')), 'app-header must stay hidden before sign-in');
    await filePage.fill('#gate-key-input', 'not-a-real-key');
    await filePage.click('#btn-gate-unlock');
    await filePage.waitForFunction(() => document.getElementById('auth-gate-status').textContent.includes('Incorrect access key'));
    assert.ok(await filePage.isVisible('#auth-gate'), 'auth-gate must stay visible after wrong key');
    // Real key unlocks and the bundled workbook snapshot loads data on file://
    await filePage.fill('#gate-key-input', 'DL-5A30D5-39970D-4D48F1');
    await filePage.click('#btn-gate-unlock');
    await filePage.waitForFunction(() => !document.getElementById('app-header').classList.contains('hidden'), null, { timeout: 8000 });
    await filePage.click('[data-tab="marriage"]');
    await filePage.waitForTimeout(400);
    assert.ok((await filePage.textContent('#marriage-table-body')).includes('Silver Tray'), 'Bundled workbook snapshot should populate Marriage Expenses on file://');
    assert.equal(fileErrors.length, 0, `file:// pageerrors:\n${fileErrors.join('\n')}`);
    await fileCtx.close();
    console.log('✓ Direct file:// open works: key gate + bundled workbook data load cleanly');
  }

  // 2) Full HTTP flow with mocked GitHub API
  const context = await browser.newContext({ viewport: { width: 1280, height: 900 }, acceptDownloads: true });
  const page = await context.newPage();

  const errors = [];
  page.on('pageerror', err => errors.push(`pageerror: ${err.message}`));
  page.on('console', msg => {
    if (msg.type() === 'error') errors.push(`console.error: ${msg.text()}`);
  });

  let remoteBytes = fixtureBytes;
  let remoteSha = 'sha_initial_1';
  let putCount = 0;
  let lastCommitMessage = '';
  let mockUser = { login: 'intruder', name: 'Random User', email: 'intruder@example.com' };
  let emailEndpointCalls = 0;

  await page.route('https://api.github.com/**', async route => {
    const req = route.request();
    const url = req.url();
    const method = req.method();
    if (url.endsWith('/user/emails')) {
      emailEndpointCalls++;
      return route.fulfill({ status: 200, contentType: 'application/json', body: '[]' });
    }
    if (url.endsWith('/user')) {
      return route.fulfill({ status: 200, contentType: 'application/json', body: JSON.stringify(mockUser) });
    }
    if (/\/repos\/gsaidheeraj\/test-repo$/.test(url)) {
      return route.fulfill({ status: 200, contentType: 'application/json', body: JSON.stringify({ full_name: 'gsaidheeraj/test-repo', default_branch: 'main' }) });
    }
    if (/\/branches\/main$/.test(url)) {
      return route.fulfill({ status: 200, contentType: 'application/json', body: JSON.stringify({ name: 'main', commit: { sha: 'branch_sha' } }) });
    }
    if (/\/contents\/data\/wealth-tracker\.xlsx/.test(url) && method === 'GET') {
      return route.fulfill({
        status: 200, contentType: 'application/json',
        body: JSON.stringify({
          name: 'wealth-tracker.xlsx', path: 'data/wealth-tracker.xlsx', sha: remoteSha,
          size: remoteBytes.length, encoding: 'base64', content: Buffer.from(remoteBytes).toString('base64'),
          html_url: 'https://github.com/gsaidheeraj/test-repo/blob/main/data/wealth-tracker.xlsx'
        })
      });
    }
    if (/\/contents\/data\/wealth-tracker\.xlsx/.test(url) && method === 'PUT') {
      const body = JSON.parse(req.postData() || '{}');
      assert.equal(body.sha, remoteSha, 'PUT must include latest SHA');
      remoteBytes = Buffer.from(body.content, 'base64');
      remoteSha = `sha_next_${++putCount}`;
      lastCommitMessage = body.message || '';
      return route.fulfill({
        status: 200, contentType: 'application/json',
        body: JSON.stringify({
          content: { sha: remoteSha, size: remoteBytes.length, html_url: 'https://github.com/gsaidheeraj/test-repo/blob/main/data/wealth-tracker.xlsx' },
          commit: { sha: `commit_${putCount}` }
        })
      });
    }
    return route.fulfill({ status: 404, contentType: 'application/json', body: JSON.stringify({ message: 'Not found: ' + url }) });
  });

  await page.goto(server.url, { waitUntil: 'networkidle' });
  assert.ok(await page.isVisible('#auth-gate'), 'App must start locked on #auth-gate');
  assert.ok(!(await page.isVisible('#app-main')), 'Main app must be hidden before sign-in');

  // A wrong access key must be rejected and keep the gate locked
  await page.fill('#gate-key-input', 'DL-WRONG-KEY-000000');
  await page.click('#btn-gate-unlock');
  await page.waitForFunction(() => document.getElementById('auth-gate-status').textContent.includes('Incorrect access key'));
  assert.ok(await page.isVisible('#auth-gate'), 'Gate must stay locked for a wrong access key');
  assert.ok(!(await page.isVisible('#app-main')), 'Main app must stay hidden for a wrong access key');
  console.log('✓ Wrong access key blocked at the gate');

  // Access-key grants are memory-only: every reload starts locked, so the
  // test unlocks with Lasya's real key (raw keys are only stored as SHA-256
  // hashes; this is the Lasya key shared for testing).
  await page.fill('#gate-key-input', 'DL-5A30D5-39970D-4D48F1');
  await page.click('#btn-gate-unlock');
  await page.waitForFunction(() => !document.getElementById('app-header').classList.contains('hidden'), null, { timeout: 8000 });
  assert.ok(await page.isVisible('#app-main'), 'app-main should show after access-key unlock');
  assert.ok((await page.textContent('#viewer-pill')).includes('Lasya'), 'Viewer pill should show Lasya');
  console.log('✓ Access-key unlock (Lasya) opens the app');

  // A saved GitHub token + repo config auto-connects once unlocked. Any valid
  // GitHub account works — no email address lookup or allowlist check.
  const injectGitHub = () => page.evaluate(() => {
    localStorage.setItem('wt2_token_v1', 'github_pat_mock_token_12345');
    localStorage.setItem('wt2_config_v1', JSON.stringify({
      repo: 'gsaidheeraj/test-repo', branch: 'main',
      path: 'data/wealth-tracker.xlsx', identityMode: 'auto', rememberToken: true
    }));
  });
  // Grants are memory-only, so every reload must be unlocked again with the key.
  const unlockWithKey = async () => {
    await page.fill('#gate-key-input', 'DL-5A30D5-39970D-4D48F1');
    await page.click('#btn-gate-unlock');
    await page.waitForFunction(() => !document.getElementById('app-header').classList.contains('hidden'), null, { timeout: 10000 });
  };
  const waitForToast = (text) => page.waitForFunction(
    (t) => document.getElementById('toast-container').textContent.includes(t), text, { timeout: 10000 }
  );

  // Any valid GitHub token connects; email/verified-email checks are gone.
  mockUser = { login: 'intruder', name: 'Random User', email: 'intruder@example.com' };
  await injectGitHub();
  await page.reload({ waitUntil: 'networkidle' });
  await unlockWithKey();
  await page.waitForFunction(() => document.getElementById('connection-label').textContent === 'Connected', null, { timeout: 15000 });
  assert.equal(emailEndpointCalls, 0, 'GitHub /user/emails must not be called — no email dependency');
  assert.ok(!(await page.isVisible('#auth-gate')), 'auth-gate should stay hidden while connected');
  assert.ok(await page.isVisible('#app-main'), 'app-main should show while connected');
  assert.ok((await page.textContent('#viewer-pill')).includes('Lasya'), 'Viewer pill should show the access-key identity (Lasya)');
  assert.equal(await page.textContent('#kpi-total-income'), '₹0');
  console.log('✓ Any valid GitHub token connects without email verification; access-key identity stays Lasya');

  // Visit all visible tabs and confirm active panels render cleanly
  const tabs = ['income', 'expenses', 'marriage', 'investments', 'loans', 'plans', 'fire', 'corpusiq', 'categories', 'overview'];
  for (const tab of tabs) {
    await page.click(`[data-tab="${tab}"]`);
    const hidden = await page.getAttribute(`#tab-${tab}`, 'class');
    assert.ok(!hidden.includes('hidden'), `tab-${tab} should be visible`);
  }
  console.log('✓ All 10 tabs switch cleanly');

  // CorpusIQ tab computes projection + FIRE KPIs
  await page.click('[data-tab="corpusiq"]');
  await page.waitForFunction(() => document.getElementById('corpusiq-kpi-cards').textContent.includes('Corpus at Horizon'), null, { timeout: 8000 });
  assert.ok((await page.textContent('#cq-fire-kpi-cards')).includes('FIRE Corpus Needed'), 'CorpusIQ FIRE KPIs should render');
  console.log('✓ CorpusIQ projection & FIRE render');

  // FIRE number must be sufficient for the full monthly SWP (never negative by
  // the end year), and CorpusIQ must read the saved FIRE plan values to suggest
  // monthly SIP, capital allocation and MF composition.
  await page.click('[data-tab="fire"]');
  await page.fill('#fire-expense', '100000');
  await page.fill('#fire-inflation', '6');
  await page.fill('#fire-retire-year', '2050');
  await page.fill('#fire-end-year', '2088');
  await page.fill('#fire-pre-ret', '8');
  await page.fill('#fire-post-ret', '8.5');
  await page.click('#btn-fire-save');
  await waitForToast('FIRE target set');
  const fireSip = await page.$$eval('#fire-kpi-cards > div', cards => {
    const card = cards.find(c => c.querySelector('p')?.textContent.includes('Monthly SIP Needed'));
    return card?.querySelectorAll('p')[1]?.textContent.trim() || '';
  });
  assert.ok(fireSip.startsWith('₹'), `FIRE tab should show monthly SIP needed, got: ${fireSip}`);
  const fireSwpRows = await page.$$eval('#fire-swp-body tr', rows =>
    rows.map(r => [...r.querySelectorAll('td')].map(td => td.textContent.trim())));
  assert.equal(fireSwpRows[0][0], '2050');
  assert.equal(fireSwpRows[fireSwpRows.length - 1][0], '2087');
  assert.ok(fireSwpRows.every(r => !r[5].startsWith('-')), 'FIRE SWP schedule must never show a negative corpus');
  assert.equal(fireSwpRows[fireSwpRows.length - 1][5], '₹0', 'FIRE SWP must deplete to ₹0 by the end year');

  await page.click('[data-tab="corpusiq"]');
  await page.waitForFunction(() => document.getElementById('cq-fire-saved-banner').textContent.includes('8%/yr'), null, { timeout: 8000 });
  assert.equal(await page.inputValue('#cq-fire-expense'), '100000', 'CorpusIQ must read FIRE monthly expense');
  assert.equal(await page.inputValue('#cq-inflation'), '6', 'CorpusIQ must read FIRE inflation');
  assert.equal(await page.inputValue('#cq-fire-postret'), '8.5', 'CorpusIQ must read FIRE SWP return');
  const cqBasis = await page.textContent('#cq-fire-basis');
  assert.ok(cqBasis.includes('FIRE Corpus Needed') && cqBasis.includes('8%/yr') && cqBasis.includes('8.5%/yr'), `CorpusIQ FIRE basis should show read-back values, got: ${cqBasis}`);
  const cqSip = await page.$$eval('#cq-fire-kpi-cards > div', cards => {
    const card = cards.find(c => c.querySelector('p')?.textContent.includes('CorpusIQ SIP Needed'));
    return card?.querySelectorAll('p')[1]?.textContent.trim() || '';
  });
  assert.equal(cqSip, fireSip, 'CorpusIQ suggested SIP total must match the FIRE tab Monthly SIP Needed');
  const cqSuggestionText = await page.textContent('#cq-fire-suggestion');
  assert.ok(cqSuggestionText.includes('Suggested Mutual Fund Composition'), 'CorpusIQ must suggest full MF composition');
  assert.ok(cqSuggestionText.includes('Large-Cap Equity') && cqSuggestionText.includes('Monthly SIP'), 'MF composition must list fund styles and monthly amounts');
  const sleeveSum = await page.$$eval('#cq-fire-suggestion > div:first-child > span', chips => chips.reduce((sum, chip) => {
    return sum + Number(chip.dataset.monthly || 0);
  }, 0));
  const parseInr = (t) => Number(t.replace(/[^0-9]/g, ''));
  assert.ok(Math.abs(sleeveSum - parseInr(cqSip)) <= 5, `Sleeve monthly budgets (${sleeveSum}) must sum to the suggested total (${parseInr(cqSip)})`);
  const cqSwpRows = await page.$$eval('#cq-swp-body tr', rows =>
    rows.map(r => [...r.querySelectorAll('td')].map(td => td.textContent.trim())));
  assert.ok(cqSwpRows.every(r => !r[4].startsWith('-')), 'CorpusIQ SWP schedule must never show a negative corpus');
  assert.equal(cqSwpRows[cqSwpRows.length - 1][4], '₹0', 'CorpusIQ SWP must deplete to ₹0 by the end year');
  assert.ok(parseInr(cqSwpRows[0][4]) > parseInr(cqSwpRows[0][1]), 'With 8.5% SWP return > 6% inflation, year-1 end corpus should exceed start corpus');
  console.log('✓ FIRE corpus matches monthly SWP; CorpusIQ reads FIRE plan and suggests matching SIP/allocation/MF mix');

  // CorpusIQ now centers on the Suggestion Plan: 3-year FD renewal model,
  // editable expected CAGRs, year-by-year balances to the end year, zero
  // contributions from retirement onward, and a merged multi-source SWP.
  assert.equal(await page.inputValue('#cq-fd-mode'), 'step3', 'FD should default to 3-year term deposits');
  assert.ok((await page.textContent('#cq-fd-hint')).includes('not a monthly SIP'), 'FD hint should explain term deposits are not a monthly SIP');
  const planRows = await page.$$eval('#cq-plan-body tr', rows =>
    rows.map(r => [...r.querySelectorAll('td')].map(td => td.textContent.trim())));
  assert.equal(planRows.length, 62, 'Plan should cover 2026–2087 for live-till 2088');
  assert.equal(planRows[0][0], '2026');
  assert.equal(planRows[planRows.length - 1][0], '2087');
  assert.equal(planRows[0][1], 'Invest');
  assert.equal(planRows[23][0], '2049');
  assert.equal(planRows[23][1], 'Invest');
  assert.equal(planRows[24][0], '2050');
  assert.equal(planRows[24][1], 'Redeem', '2050 is the first redemption year');
  assert.ok(planRows.slice(24).every(r => r[2] === '—'), 'No contributions are allowed from 2050 onward');
  assert.ok(planRows.slice(0, 24).every(r => r[3] === '—'), 'No SWP withdrawals should show before retirement');
  assert.ok(planRows.every(r => !r.slice(4).some(c => c.startsWith('-'))), 'Sleeve balances must never be negative');
  assert.ok(planRows[0][5].includes('3-yr FD') && !planRows[24][5].includes('yr FD'),
    'FD should be shown as an annual lump-sum term deposit during accumulation only');

  const fdSuggestion = await page.textContent('#cq-fire-suggestion');
  assert.ok(fdSuggestion.includes('not a monthly SIP'), 'Suggestion card should explain FD is not a monthly SIP');
  assert.ok(fdSuggestion.includes('/yr') && fdSuggestion.includes('set aside'),
    'FD row should show annual term-deposit amount and monthly set-aside');

  const rateRows = await page.$$eval('#cq-rate-path-body tr', rows =>
    rows.map(r => [...r.querySelectorAll('td')].map(td => td.textContent.trim())));
  assert.equal(rateRows.length, 62, 'Rate path should cover every plan year');
  const rateByYear = Object.fromEntries(rateRows.map(r => [r[0], r]));
  assert.equal(rateByYear['2026'][2], '6.75%', 'FD starts at 6.75% gross');
  assert.equal(rateByYear['2028'][2], '6.75%', 'FD rate holds through the first 3-year term');
  assert.equal(rateByYear['2029'][2], '6.39%', 'FD rate steps down by 36 bps at the first renewal');
  assert.equal(rateByYear['2026'][4], '7.10%', 'PPF starts at 7.10%');
  assert.equal(rateByYear['2027'][4], '7.00%', 'PPF glides down 10 bps per year');
  assert.equal(rateByYear['2026'][5], '9.50%');
  assert.equal(rateByYear['2026'][6], '9.00%');

  // 5-year FD tenure holds the rate for 5 years, then steps down by 60 bps.
  await page.selectOption('#cq-fd-mode', 'step5');
  await page.waitForTimeout(200);
  assert.ok((await page.textContent('#cq-fd-hint')).includes('5-year lump-sum term deposit'));
  const rateRows5 = await page.$$eval('#cq-rate-path-body tr', rows =>
    rows.map(r => [...r.querySelectorAll('td')].map(td => td.textContent.trim())));
  const rateByYear5 = Object.fromEntries(rateRows5.map(r => [r[0], r]));
  assert.equal(rateByYear5['2030'][2], '6.75%', '5-year FD holds 6.75% through year 5 (2030)');
  assert.equal(rateByYear5['2031'][2], '6.15%', '5-year FD steps down 60 bps at its first renewal (2031)');
  await page.selectOption('#cq-fd-mode', 'step3');
  await page.waitForTimeout(200);
  assert.equal(await page.inputValue('#cq-fd-mode'), 'step3');

  const multiRows = await page.$$eval('#cq-multi-swp-body tr', rows =>
    rows.map(r => [...r.querySelectorAll('td')].map(td => td.textContent.trim())));
  assert.equal(multiRows.length, 38, 'Multi-source SWP should cover 2050–2087');
  assert.equal(multiRows[0][0], '2050');
  assert.equal(multiRows[multiRows.length - 1][0], '2087');
  assert.ok((await page.textContent('#cq-multi-swp-note')).includes('Pro-rata'), 'Default merge rule is pro-rata');
  assert.ok(multiRows[0].slice(3, 8).every(c => c && c !== '—'), 'Pro-rata SWP must show withdrawals from all five sleeves');

  // Waterfall merger spends FD/PPF first and preserves the growth sleeves.
  await page.selectOption('#cq-withdraw-mode', 'waterfall');
  await page.waitForTimeout(150);
  assert.ok((await page.textContent('#cq-multi-swp-note')).includes('Waterfall'));
  const waterfallFirst = await page.$eval('#cq-multi-swp-body tr', r =>
    [...r.querySelectorAll('td')].map(td => td.textContent.trim()));
  assert.equal(waterfallFirst[0], '2050');
  assert.ok(waterfallFirst[4] && waterfallFirst[4] !== '₹0', 'Waterfall SWP must start with Fixed Deposits');
  assert.equal(waterfallFirst[3], '₹0', 'Waterfall SWP must not redeem Mutual Funds while FD covers the withdrawal');
  await page.selectOption('#cq-withdraw-mode', 'pro-rata');
  await page.waitForTimeout(150);

  // Expected CAGR is user-editable and drives the projection immediately.
  const beforePlanEnd = planRows[planRows.length - 1].join('|');
  const beforeMfCagr = await page.textContent('#cq-mf-cagr');
  await page.locator('#cq-mf-body input[data-cq-mf-id]').first().fill('5');
  await page.waitForTimeout(200);
  const afterPlanEnd = await page.$eval('#cq-plan-body tr:last-child', r =>
    [...r.querySelectorAll('td')].map(td => td.textContent.trim()).join('|'));
  assert.notEqual(await page.textContent('#cq-mf-cagr'), beforeMfCagr, 'MF blended CAGR must update');
  assert.notEqual(afterPlanEnd, beforePlanEnd, 'Year-by-year projection must recalculate when expected CAGR changes');
  await page.click('#btn-cq-mf-reset');
  await page.waitForTimeout(200);
  const resetPlanEnd = await page.$eval('#cq-plan-body tr:last-child', r =>
    [...r.querySelectorAll('td')].map(td => td.textContent.trim()).join('|'));
  assert.equal(resetPlanEnd, beforePlanEnd, 'Reset CAGRs should restore the original projection');

  // Exact sleeve-path sizing solves the merged plan to zero at the end year,
  // while Auto still honors the saved FIRE target when a build return exists.
  assert.equal(await page.inputValue('#cq-sizing-mode'), 'auto');
  assert.equal(await page.textContent('#cq-total-sip'), cqSip, 'Auto mode with a saved FIRE target keeps the FIRE-matched SIP');
  await page.selectOption('#cq-sizing-mode', 'exact');
  await page.waitForTimeout(250);
  const exactSipText = await page.textContent('#cq-total-sip');
  assert.notEqual(exactSipText, cqSip, 'Exact sleeve-path sizing should differ from FIRE target sizing');
  const exactLastPlan = await page.$eval('#cq-plan-body tr:last-child', r =>
    [...r.querySelectorAll('td')].map(td => td.textContent.trim()));
  assert.equal(exactLastPlan[0], '2087');
  assert.equal(exactLastPlan[9], '₹0', 'Exact sleeve-path plan must end at ₹0');
  const exactLastSwp = await page.$eval('#cq-multi-swp-body tr:last-child', r =>
    [...r.querySelectorAll('td')].map(td => td.textContent.trim()));
  assert.equal(exactLastSwp[0], '2087');
  assert.equal(exactLastSwp[8], '₹0', 'Exact multi-source SWP must deplete corpus to ₹0');
  await page.selectOption('#cq-sizing-mode', 'auto');
  await page.waitForTimeout(250);
  assert.equal(await page.textContent('#cq-total-sip'), cqSip, 'Auto mode should return to the FIRE-matched SIP');

  // Yearly SIP step-up is optional and user-editable: unchecking it keeps the
  // monthly SIP flat (0%); a custom 10% changes the required Year-1 SIP.
  assert.equal(await page.isChecked('#cq-stepup-enabled'), true);
  assert.equal(await page.inputValue('#cq-stepup'), '6');
  const stepRows = await page.$$eval('#cq-plan-body tr', rows =>
    rows.slice(0, 2).map(r => [...r.querySelectorAll('td')].map(td => td.textContent.trim())));
  assert.notEqual(stepRows[0][2], stepRows[1][2], 'Default 6% step-up should grow the monthly SIP yearly');
  await page.uncheck('#cq-stepup-enabled');
  await page.waitForTimeout(250);
  assert.equal(await page.isDisabled('#cq-stepup'), true, 'Step-up % input should disable when optional step-up is off');
  const flatSip = await page.textContent('#cq-total-sip');
  assert.notEqual(flatSip, cqSip, 'Flat SIP should require a different Year-1 amount');
  assert.ok((await page.textContent('#cq-fire-suggestion-sub')).includes('flat SIP'), 'Suggestion should state flat SIP when step-up is off');
  const flatRows = await page.$$eval('#cq-plan-body tr', rows =>
    rows.slice(0, 2).map(r => [...r.querySelectorAll('td')].map(td => td.textContent.trim())));
  assert.equal(flatRows[0][2], flatRows[1][2], 'With step-up off, monthly SIP must stay flat year to year');
  await page.check('#cq-stepup-enabled');
  await page.waitForTimeout(250);
  assert.equal(await page.textContent('#cq-total-sip'), cqSip, 'Re-enabling step-up should restore the default plan');
  await page.fill('#cq-stepup', '10');
  await page.waitForTimeout(250);
  const tenPctSip = await page.textContent('#cq-total-sip');
  assert.notEqual(tenPctSip, cqSip, 'Custom step-up % must recalculate the suggested SIP');
  assert.ok((await page.textContent('#cq-fire-suggestion-sub')).includes('10% yearly SIP step-up'));
  const tenRows = await page.$$eval('#cq-plan-body tr', rows =>
    rows.slice(0, 2).map(r => [...r.querySelectorAll('td')].map(td => td.textContent.trim())));
  assert.notEqual(tenRows[0][2], tenRows[1][2], '10% step-up should grow the monthly SIP yearly');
  await page.fill('#cq-stepup', '6');
  await page.waitForTimeout(250);
  assert.equal(await page.textContent('#cq-total-sip'), cqSip, 'Restoring 6% step-up should restore the default plan');
  console.log('✓ CorpusIQ suggestion plan, 2050 cutoff, 3-yr FD path and merged multi-source SWP work');

  // Add Income & verify committed Excel contains it
  const beforePuts = putCount;
  await page.click('[data-tab="income"]');
  await page.fill('#inc-amount', '75000');
  await page.fill('#inc-desc', 'GitHub Sync Test Salary');
  await page.click('#form-income button[type="submit"]');
  await page.waitForFunction(() => document.getElementById('income-table-body').textContent.includes('GitHub Sync Test Salary'));
  for (let i = 0; i < 40 && putCount <= beforePuts; i++) await page.waitForTimeout(250);
  assert.ok(putCount > beforePuts, `Adding income must PUT updated Excel workbook to GitHub\npage errors:\n${errors.join('\n')}`);
  assert.ok(lastCommitMessage.includes('GitHub Sync Test Salary'), `Unexpected commit message: ${lastCommitMessage}`);
  console.log('✓ Income add commits updated Excel workbook to GitHub');

  // Add Expense
  await page.click('[data-tab="expenses"]');
  await page.fill('#exp-item', 'E2E Groceries');
  await page.fill('#exp-amount', '2500');
  await page.click('#form-expense button[type="submit"]');
  assert.ok((await page.textContent('#expense-table-body')).includes('E2E Groceries'));
  console.log('✓ Expense form adds entry');

  // Marriage expense + split calculator
  await page.click('[data-tab="marriage"]');
  await page.fill('#mar-desc', 'E2E Venue Advance');
  await page.fill('#mar-amount', '100000');
  await page.waitForFunction(() => document.getElementById('mar-dheeraj-share').value === '50000');
  await page.click('[data-action="mar-split"][data-percent="100"]');
  assert.equal(await page.inputValue('#mar-dheeraj-share'), '100000');
  assert.equal(await page.inputValue('#mar-lasya-share'), '0');
  await page.click('[data-action="mar-split"][data-percent="50"]');
  await page.selectOption('#mar-paid-by', 'Dheeraj');
  await page.click('#form-marriage button[type="submit"]');
  // Settlement aggregates ALL marriage expenses (the workbook now has real data),
  // so just assert a settlement state is rendered rather than a fixed amount.
  const settlementText = await page.textContent('#marriage-settlement');
  assert.ok(/owes|Settled/.test(settlementText), `Unexpected settlement text: ${settlementText}`);
  console.log('✓ Marriage split calculator & settlement summary work');

  // Overview tracks only income, expenses, assets and liabilities — never marriage expenses
  await page.click('[data-tab="overview"]');
  assert.equal(await page.textContent('#kpi-total-income'), '₹75,000');
  assert.equal(await page.textContent('#kpi-total-expenses'), '₹2,500', 'Overview expenses must exclude the marriage expense');
  assert.equal(await page.textContent('#kpi-expenses-sub'), 'Need, Want & Luxury');
  assert.equal(await page.textContent('#kpi-net-cashflow'), '₹72,500');
  assert.equal(await page.textContent('#kpi-savings-rate'), '96.7%');
  const overviewText = await page.textContent('#tab-overview');
  assert.ok(!/Marriage|marriage expense/.test(overviewText), 'Overview tab must not mention or display marriage expenses');
  console.log('✓ Overview excludes marriage expenses and tracks income, expenses, assets & liabilities only');

  // Assets: Pre-Marriage / Post-Marriage (categories -> holdings) + Real Estate third top-level row, CRUD + three-tab Excel split
  await page.click('[data-tab="investments"]');
  let invBody = await page.textContent('#investment-table-body');
  assert.ok(invBody.includes('Pre-Marriage') && invBody.includes('Post-Marriage') && invBody.includes('Real Estate'), 'Assets ledger must show Pre-Marriage, Post-Marriage and Real Estate top-level rows');
  assert.ok(!invBody.includes('2 BHK Flat'), 'Holdings should be collapsed under phase/asset-class rows initially');

  await page.locator('[data-key="phase::Post-Marriage"]').first().click();
  const postCategoryLabels = await page.evaluate(() =>
    [...new Set([...document.querySelectorAll('[data-key^="phase::Post-Marriage::category::"]')].map(el => el.textContent.trim()).filter(Boolean))]
  );
  assert.deepEqual(postCategoryLabels, ['Stocks', 'Mutual Funds', 'PPF', 'EPF', 'Gold & Commodities'], 'Post-Marriage expansion must show Stocks, Mutual Funds, PPF, EPF and Gold & Commodities');

  await page.locator('[data-key="phase::Pre-Marriage"]').first().click();
  const preCategoryLabels = await page.evaluate(() =>
    [...new Set([...document.querySelectorAll('[data-key^="phase::Pre-Marriage::category::"]')].map(el => el.textContent.trim()).filter(Boolean))]
  );
  assert.deepEqual(preCategoryLabels, ['Stocks', 'Mutual Funds', 'PPF', 'EPF', 'Gold & Commodities'], 'Pre-Marriage expansion must show Stocks, Mutual Funds, PPF, EPF and Gold & Commodities');

  // Real Estate is the third top-level row and expands directly to properties (no redundant category row)
  await page.locator('[data-key="phase::Real Estate"]').first().click();
  const realEstateCategoryRows = await page.evaluate(() => document.querySelectorAll('[data-key^="phase::Real Estate::category::"]').length);
  assert.equal(realEstateCategoryRows, 0, 'Real Estate must expand directly to assets without a category row');

  // 2 BHK flat: single asset row under Real Estate; expansion breaks out Down Payment + Loan (nested loan-funded component)
  const flatBody = await page.textContent('#investment-table-body');
  assert.ok(flatBody.includes('2 BHK Flat'), '2 BHK Flat row must render under the Real Estate row');
  assert.ok(!flatBody.includes('2 BHK Flat — Down Payment') && !flatBody.includes('2 BHK Flat — Loan'), '2 BHK must be a single asset row, not split derived rows');
  assert.ok(flatBody.includes('₹95,00,000'), '2 BHK Flat row must show the full ₹95,00,000 asset value');
  await page.locator('[data-key="fundasset::inv_flat_2bhk"]').first().click();
  const panelText = await page.evaluate(() => [...document.querySelectorAll('#investment-table-body td[colspan="10"]')].map(td => td.innerText).join('\n'));
  assert.ok(panelText.includes('2 BHK Flat — Funding Breakdown'), '2 BHK Flat expansion must show funding breakdown');
  assert.ok(panelText.includes('Down Payment') && panelText.includes('₹50,00,000') && panelText.includes('Dheeraj Parents'), 'Funding breakdown must show 50L down payment paid by Dheeraj Parents');
  assert.ok(panelText.includes('Loan Amount') && panelText.includes('₹45,00,000') && panelText.includes('LIC Home Loan'), 'Funding breakdown must show 45L LIC Home Loan');
  assert.ok(/in the name of/i.test(panelText) && panelText.includes('Dheeraj'), 'Funding breakdown must show loan in the name of Dheeraj');
  await page.locator('[data-key="fundasset::inv_flat_2bhk::loan"]').first().click();
  const nestedLoanText = await page.evaluate(() => {
    const toggle = document.querySelector('[data-key="fundasset::inv_flat_2bhk"]');
    return toggle?.closest('tr')?.nextElementSibling?.innerText || '';
  });
  assert.ok(nestedLoanText.includes('Loan-funded component — ₹45,00,000 via LIC Home Loan (Dheeraj)'), `Expanding Loan Amount under 2 BHK Flat must show loan-funded component, got: ${nestedLoanText.slice(0, 400)}`);
  assert.ok(nestedLoanText.includes('Dheeraj Parents') && nestedLoanText.includes('Total — 37 payments'), 'Nested loan-funded component must show payer breakdown and payment total');
  console.log('✓ Pre/Post-Marriage categories + third Real Estate row and 2 BHK funding breakdown work');

  // Add/delete directly under the Real Estate row (+ Add prefills Real Estate category and Buy type)
  const realEstateRow = page.locator('#investment-table-body tr', { has: page.locator('[data-key="phase::Real Estate"]') });
  await realEstateRow.locator('[data-action="add-investment"]').click();
  assert.equal(await page.inputValue('#inv-phase'), 'Real Estate', 'Real Estate + Add must prefill phase');
  assert.equal(await page.inputValue('#inv-category'), 'Real Estate', 'Real Estate + Add must prefill category');
  assert.equal(await page.inputValue('#inv-type'), 'Buy', 'Real Estate + Add must prefill Buy type');
  await page.fill('#inv-asset', 'E2E Plot');
  await page.fill('#inv-platform', 'Self');
  await page.fill('#inv-invested', '100000');
  await page.fill('#inv-current', '120000');
  await page.fill('#inv-notes', 'Temporary Real Estate row');
  await page.click('#form-investment button[type="submit"]');
  await page.waitForFunction(() => document.getElementById('investment-table-body').textContent.includes('E2E Plot'), null, { timeout: 8000 });
  assert.ok((await page.textContent('#investment-table-body')).includes('E2E Plot'), 'New Real Estate asset must appear under the Real Estate row');
  const plotRow = page.locator('#investment-table-body tr').filter({ hasText: 'E2E Plot' }).first();
  await plotRow.locator('[data-action="delete"]').click();
  assert.ok((await page.textContent('#delete-modal-text')).includes('E2E Plot'), 'Delete confirmation must name the Real Estate asset');
  await page.click('#btn-confirm-delete');
  assert.ok(!(await page.textContent('#investment-table-body')).includes('E2E Plot'), 'Deleted Real Estate asset must disappear');
  console.log('✓ Real Estate row direct add/delete works');

  // Add a Pre-Marriage stock via the category row + Add button (prefills phase/category/type)
  const preStocksRow = page.locator('#investment-table-body tr', { has: page.locator('[data-key="phase::Pre-Marriage::category::Indian Equities"]') });
  await preStocksRow.locator('[data-action="add-investment"]').click();
  assert.equal(await page.inputValue('#inv-phase'), 'Pre-Marriage', 'Category + Add must prefill phase');
  assert.equal(await page.inputValue('#inv-category'), 'Indian Equities', 'Category + Add must prefill category');
  assert.equal(await page.inputValue('#inv-type'), 'Existing Holding', 'Pre-Marriage + Add must prefill Existing Holding');
  assert.equal(await page.inputValue('#inv-date') !== '', true, 'Add flow must prefill a date');
  await page.fill('#inv-asset', 'TCS');
  await page.fill('#inv-platform', 'INDstocks');
  await page.fill('#inv-invested', '35000');
  await page.fill('#inv-current', '40000');
  await page.fill('#inv-notes', 'Pre-Marriage | Stocks | Qty: 10 | Avg Cost: 3500 | LTP: 4000');
  await page.click('#form-investment button[type="submit"]');
  invBody = await page.textContent('#investment-table-body');
  assert.ok(invBody.includes('TCS'), 'Newly added asset must appear in its expanded phase/category');
  assert.ok(invBody.includes('Pre-Marriage'), 'Pre-Marriage phase row must remain visible');

  // Edit the newly added stock row
  const tcsRow = page.locator('#investment-table-body table tbody tr').filter({ hasText: 'TCS' }).first();
  await tcsRow.locator('[data-action="edit"]').click();
  assert.ok((await page.textContent('#inv-form-title')).includes('Edit Asset Holding'), 'Edit row must load the asset into the form');
  assert.equal(await page.inputValue('#inv-asset'), 'TCS');
  await page.fill('#inv-current', '42000');
  await page.click('#form-investment button[type="submit"]');
  const editedTcsText = await page.locator('#investment-table-body table tbody tr').filter({ hasText: 'TCS' }).first().textContent();
  assert.ok(editedTcsText.includes('42,000'), `Edited current value should render, got: ${editedTcsText}`);
  console.log('✓ Add and edit an asset through the hierarchical ledger works');

  // Add then delete a PPF asset to verify CRUD in another required category
  const postPpfRow = page.locator('#investment-table-body tr', { has: page.locator('[data-key="phase::Post-Marriage::category::PPF"]') });
  await postPpfRow.locator('[data-action="add-investment"]').click();
  assert.equal(await page.inputValue('#inv-phase'), 'Post-Marriage');
  assert.equal(await page.inputValue('#inv-category'), 'PPF');
  assert.equal(await page.inputValue('#inv-type'), 'Existing Holding');
  await page.fill('#inv-asset', 'E2E PPF Temp');
  await page.fill('#inv-platform', 'SBI');
  await page.fill('#inv-invested', '1000');
  await page.fill('#inv-current', '1100');
  await page.fill('#inv-notes', 'Temporary PPF row');
  await page.click('#form-investment button[type="submit"]');
  await page.waitForFunction(() => document.getElementById('investment-table-body').textContent.includes('E2E PPF Temp'), null, { timeout: 8000 });
  assert.ok((await page.textContent('#investment-table-body')).includes('E2E PPF Temp'), 'PPF asset must appear under Post-Marriage > PPF');
  const ppfTempRow = page.locator('#investment-table-body tr').filter({ hasText: 'E2E PPF Temp' }).first();
  await ppfTempRow.locator('[data-action="delete"]').click();
  assert.ok((await page.textContent('#delete-modal-text')).includes('E2E PPF Temp'), 'Delete confirmation must name the PPF asset');
  await page.click('#btn-confirm-delete');
  assert.ok(!(await page.textContent('#investment-table-body')).includes('E2E PPF Temp'), 'Deleted PPF asset must disappear from the ledger');
  console.log('✓ Add and delete in PPF category works');

  // Compact ledger + expanded panels must fit without sideways scrolling at laptop widths
  for (const width of [1092, 1024]) {
    await page.setViewportSize({ width, height: 900 });
    await page.waitForTimeout(100);
    const overflowing = await page.evaluate(() => [...document.querySelectorAll('#tab-investments .overflow-x-auto')]
      .map(el => ({ clientWidth: el.clientWidth, scrollWidth: el.scrollWidth }))
      .filter(m => m.scrollWidth > m.clientWidth + 1));
    assert.equal(overflowing.length, 0, `Investments ledger and expansions must fit without sideways scroll at ${width}px: ${JSON.stringify(overflowing)}`);
  }
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.waitForTimeout(100);
  console.log('✓ Assets ledger and expanded panels fit at 1092px and 1024px without horizontal scrolling');

  // Loans + Loan payment + cascade delete
  await page.click('[data-tab="loans"]');
  await page.fill('#loan-name', 'E2E Car Loan');
  await page.fill('#loan-counterparty', 'ICICI');
  await page.fill('#loan-principal', '500000');
  await page.fill('#loan-rate', '9');
  await page.fill('#loan-emi', '10000');
  await page.click('#form-loan button[type="submit"]');
  await page.fill('#lpay-amount', '10000');
  await page.fill('#lpay-principal', '6500');
  assert.equal(await page.textContent('#lpay-interest-preview'), '₹3,500');
  await page.click('#form-loan-payment button[type="submit"]');
  assert.ok((await page.textContent('#loan-table-body')).includes('4,93,500'));
  await page.click('#loan-table-body [data-action="delete"]');
  assert.ok((await page.textContent('#delete-modal-note')).includes('1 linked loan payment'));
  await page.click('#btn-confirm-delete');
  const loansBodyAfterDelete = await page.textContent('#loan-table-body');
  assert.ok(!loansBodyAfterDelete.includes('E2E Car Loan'), 'Deleted loan must be removed from Loans ledger');
  assert.ok(!loansBodyAfterDelete.includes('Loan no longer in ledger'), 'Cascaded loan payment must be removed, not left as an orphan');
  console.log('✓ Loan, payment preview & cascading delete modal work');

  // Liabilities + FY repayment summary (merged into the Loans, Liabilities & Payments tab)
  assert.ok((await page.textContent('#liability-kpi-cards')).includes('Total Debt'));
  // The seeded LIC house loan drives Total Debt: ₹26,18,000.14 outstanding.
  assert.ok((await page.textContent('#liability-kpi-cards')).includes('26,18,000.14'), 'Total Debt must include the LIC house loan outstanding');
  await page.locator('#loan-table-body [data-action="toggle-loan"][data-id="loan_lic_home_loan"]').click();
  let loanBodyText = await page.textContent('#loan-table-body');
  assert.ok(loanBodyText.includes('LIC Home Loan'), 'Seeded LIC house loan must render in Loans ledger');
  assert.ok(loanBodyText.includes('FY 2026-27') && loanBodyText.includes('FY 2025-26') && loanBodyText.includes('FY 2024-25'), 'Seeded loan FY blocks must render');
  await page.locator('#loan-table-body [data-action="toggle-loan-fy"][data-key="loan_lic_home_loan::2026-27"]').click();
  loanBodyText = await page.textContent('#loan-table-body');
  assert.ok(loanBodyText.includes('Part prepayment') && loanBodyText.includes('Net Banking') && loanBodyText.includes('Dheeraj Parents'), 'Seeded loan payments must render under their FY');
  assert.ok((await page.textContent('#liability-table-body')).includes('No liabilities yet'), 'Liabilities ledger starts empty — debts live in Loans');
  await page.fill('#lia-name', 'E2E Debt');
  await page.fill('#lia-outstanding', '100000');
  await page.click('#form-liability button[type="submit"]');
  assert.ok((await page.textContent('#liability-table-body')).includes('E2E Debt'));
  await page.fill('#lia-pay-fy', '2026-27');
  await page.fill('#lia-pay-principal', '80000');
  await page.fill('#lia-pay-interest', '340000');
  assert.equal(await page.textContent('#lia-pay-total-preview'), '₹4,20,000.00');
  await page.click('#form-liability-payment button[type="submit"]');
  assert.ok((await page.textContent('#liability-payment-table-body')).includes('FY 2026-27'));
  console.log('✓ Liabilities & FY repayment summaries work');

  // Categories & Lists add + verify dropdown updated
  await page.click('[data-tab="categories"]');
  await page.fill('form[data-list-form="incomeSources"] input', 'E2E Consulting');
  await page.click('form[data-list-form="incomeSources"] button[type="submit"]');
  await page.click('[data-tab="income"]');
  assert.ok((await page.textContent('#inc-source')).includes('E2E Consulting'));
  console.log('✓ Categories & Lists live-update dropdowns');

  // Wait for final queued sync to finish & verify committed workbook
  await page.waitForFunction(() => document.getElementById('pending-pill').classList.contains('hidden') && document.getElementById('connection-label').textContent === 'Connected');
  await page.waitForTimeout(400);
  const committedParsed = await parseWorkbook(ExcelJS, remoteBytes);
  assert.ok(committedParsed.presentSheets.includes('Pre-Marriage Assets'), 'Committed workbook must include Pre-Marriage Assets tab');
  assert.ok(committedParsed.presentSheets.includes('Post-Marriage Assets'), 'Committed workbook must include Post-Marriage Assets tab');
  assert.ok(committedParsed.presentSheets.includes('Real Estate Assets'), 'Committed workbook must include Real Estate Assets tab');
  assert.ok(!committedParsed.presentSheets.includes('Investments'), 'Committed workbook must not keep the old single Investments tab');
  const committedTcs = committedParsed.ledgers.investments.find(r => r.asset === 'TCS');
  assert.ok(committedTcs, 'Added TCS asset must be committed in the workbook');
  assert.equal(committedTcs.phase, 'Pre-Marriage', 'TCS must be saved in the Pre-Marriage Assets tab');
  assert.equal(committedTcs.current, 42000, 'Edited TCS current value must be committed');
  assert.equal(
    committedParsed.ledgers.investments.find(r => r.id === 'inv_flat_2bhk').phase,
    'Real Estate',
    '2 BHK property must be saved in the Real Estate Assets tab'
  );
  assert.ok(!committedParsed.ledgers.investments.some(r => r.asset === 'E2E Plot'), 'Deleted Real Estate asset must not remain in committed workbook');
  assert.ok(!committedParsed.ledgers.investments.some(r => r.asset === 'E2E PPF Temp'), 'Deleted PPF asset must not remain in committed workbook');
  assert.ok(committedParsed.auditLog.some(ev => ev.ledger === 'Pre-Marriage Assets' && ev.description.includes('TCS')), 'Committed audit log should reference the Pre-Marriage Assets tab');
  assert.ok(committedParsed.auditLog.some(ev => ev.ledger === 'Real Estate Assets' && ev.description.includes('E2E Plot')), 'Committed audit log should reference the Real Estate Assets tab');
  assert.ok(committedParsed.ledgers.income.some(r => r.description === 'GitHub Sync Test Salary' && r.amount === 75000));
  assert.ok(committedParsed.auditLog.some(ev => ev.description.includes('GitHub Sync Test Salary')));
  assert.ok(!committedParsed.ledgers.loans.some(r => r.name === 'E2E Car Loan'), 'Deleted loan must not remain in committed workbook');
  assert.ok(!committedParsed.ledgers.loanPayments.some(p => p.loanName === 'E2E Car Loan'), 'Cascaded loan payment must not remain in committed workbook');
  assert.ok(committedParsed.auditLog.some(ev => ev.description.includes('Lasya') || ev.user === 'Lasya'));
  assert.ok(committedParsed.accessLog.length >= 1);

  // Committed workbook at rest: data sheets encrypted, Audit/Access logs plaintext.
  const rawCommittedWb = new ExcelJS.Workbook();
  await rawCommittedWb.xlsx.load(remoteBytes);
  for (const ws of rawCommittedWb.worksheets) {
    const isLog = ['access log', 'audit log'].includes(ws.name.trim().toLowerCase());
    ws.eachRow({ includeEmpty: false }, row => {
      row.eachCell({ includeEmpty: false }, cell => {
        if (cell.value === null || cell.value === undefined || cell.value === '') return;
        const encrypted = typeof cell.value === 'string' && cell.value.startsWith(ENCRYPTED_CELL_PREFIX);
        if (isLog) assert.equal(encrypted, false, `${ws.name}!${cell.address} must stay plaintext in committed workbook`);
        else assert.ok(encrypted, `${ws.name}!${cell.address} must be encrypted in committed workbook`);
      });
    });
  }
  const rawCommittedAudit = rawCommittedWb.getWorksheet('Audit Log');
  assert.equal(rawCommittedAudit.getCell('A1').value, 'Timestamp');
  assert.ok(String(rawCommittedAudit.getColumn(7).values.join(' ')).includes('TCS'), 'Raw Audit Log must include readable TCS entry');
  const rawCommittedAccess = rawCommittedWb.getWorksheet('Access Log');
  assert.equal(rawCommittedAccess.getCell('A1').value, 'Session ID');
  assert.ok(rawCommittedAccess.rowCount >= 2, 'Raw Access Log must include readable session rows');
  console.log('✓ Committed workbook encrypts data cells, keeps Audit/Access logs plaintext');

  // Download Excel exports decoded/plaintext values with live Dashboard
  // formulas and both Audit Log and Access Log tabs included.
  await page.click('[data-tab="overview"]');
  const downloadPromise = page.waitForEvent('download');
  await page.click('#btn-download-excel');
  const download = await downloadPromise;
  assert.equal(download.suggestedFilename(), 'wealth-tracker.xlsx');
  const downloadedBytes = fs.readFileSync(await download.path());
  const downloadedWb = new ExcelJS.Workbook();
  await downloadedWb.xlsx.load(downloadedBytes);
  assert.equal(downloadedWb.getWorksheet('Dashboard').getCell('A5').value.formula, 'SUM(Income!E2:E100000)', 'Downloaded workbook must be decoded with live Dashboard formulas');
  assert.equal(downloadedWb.getWorksheet('Pre-Marriage Assets').getCell('A1').value, 'Date', 'Downloaded data cells must be plaintext');
  let downloadedHasTcs = false;
  const downloadedTcsFound = [];
  for (const ws of downloadedWb.worksheets) {
    ws.eachRow({ includeEmpty: false }, row => {
      row.eachCell({ includeEmpty: false }, cell => {
        if (typeof cell.value === 'string') {
          assert.equal(cell.value.startsWith(ENCRYPTED_CELL_PREFIX), false, `Downloaded ${ws.name}!${cell.address} must be decoded`);
          if (ws.name === 'Pre-Marriage Assets' && cell.value.includes('TCS')) downloadedHasTcs = true;
        }
        if (ws.name === 'Pre-Marriage Assets') downloadedTcsFound.push(cell.value);
      });
    });
  }
  assert.ok(downloadedHasTcs || downloadedTcsFound.some(v => String(v).includes('TCS')), 'Downloaded Assets sheet must contain plaintext TCS row');
  const downloadedAudit = downloadedWb.getWorksheet('Audit Log');
  assert.ok(downloadedAudit && downloadedAudit.rowCount >= 2, 'Downloaded workbook must include Audit Log rows');
  assert.equal(downloadedAudit.getCell('A1').value, 'Timestamp');
  assert.ok(String(downloadedAudit.getColumn(7).values.join(' ')).includes('TCS'), 'Downloaded Audit Log must include TCS entry');
  const downloadedAccess = downloadedWb.getWorksheet('Access Log');
  assert.ok(downloadedAccess && downloadedAccess.rowCount >= 2, 'Downloaded workbook must include Access Log rows');
  assert.equal(downloadedAccess.getCell('A1').value, 'Session ID');
  console.log('✓ Downloaded Excel is decoded and includes Audit Log & Access Log tabs');

  // Lock signs out back to the access-key gate (and stays locked on reload)
  await page.click('#btn-lock');
  await page.waitForFunction(() => !document.getElementById('auth-gate').classList.contains('hidden'));
  assert.ok(!(await page.isVisible('#app-main')), 'Main app must hide after Lock');
  await page.reload({ waitUntil: 'networkidle' });
  assert.ok(await page.isVisible('#auth-gate'), 'Gate must stay locked after reload — grant was cleared');
  console.log('✓ Lock signs out back to the access-key gate');

  assert.equal(errors.length, 0, `Unexpected browser errors:\n${errors.join('\n')}`);
  await context.close();

  // 3) Fresh "new device" static-hosting flow: the deployment build injects
  // runtime config from repository secrets, and the app auto-connects right
  // after access-key unlock without asking for PAT/repo details.
  {
    const runtimeDir = fs.mkdtempSync(path.join(os.tmpdir(), 'wt-pages-'));
    try {
      const runtimeFile = path.join(runtimeDir, 'runtime-config.js');
      writeStaticRuntimeConfig({
        rootDir: runtimeDir,
        outFile: runtimeFile,
        env: {
          WEALTH_TRACKER_PAT: 'github_pat_runtime_secret_123',
          WEALTH_TRACKER_REPO: 'gsaidheeraj/test-repo',
          WEALTH_TRACKER_BRANCH: 'main',
          WEALTH_TRACKER_WORKBOOK_PATH: 'data/wealth-tracker.xlsx'
        }
      });
      const runtimeJs = fs.readFileSync(runtimeFile, 'utf8');

      const freshContext = await browser.newContext({ viewport: { width: 1280, height: 900 } });
      const freshPage = await freshContext.newPage();
      const freshErrors = [];
      freshPage.on('pageerror', err => freshErrors.push(`pageerror: ${err.message}`));
      freshPage.on('console', msg => {
        if (msg.type() === 'error') freshErrors.push(`console.error: ${msg.text()}`);
      });

      let runtimeAuth = '';
      let runtimeUserGets = 0;
      let runtimeWorkbookGets = 0;
      let runtimePuts = 0;
      let runtimeSha = 'sha_pages_initial';
      await freshPage.route('**/api/app-config', route => route.fulfill({ status: 404, contentType: 'application/json', body: '{"ok":false}' }));
      await freshPage.route('**/assets/js/runtime-config.js', route => route.fulfill({
        status: 200, contentType: 'application/javascript', body: runtimeJs
      }));
      await freshPage.route('https://api.github.com/**', async route => {
        const req = route.request();
        const url = req.url();
        const method = req.method();
        runtimeAuth = req.headers()['authorization'] || runtimeAuth;
        if (url.endsWith('/user')) {
          runtimeUserGets++;
          return route.fulfill({ status: 200, contentType: 'application/json', body: JSON.stringify({ login: 'saidheerajgummadi', name: 'Deploy User' }) });
        }
        if (/\/contents\/data\/wealth-tracker\.xlsx/.test(url) && method === 'GET') {
          runtimeWorkbookGets++;
          return route.fulfill({
            status: 200, contentType: 'application/json',
            body: JSON.stringify({
              name: 'wealth-tracker.xlsx', path: 'data/wealth-tracker.xlsx', sha: runtimeSha,
              size: fixtureBytes.length, encoding: 'base64', content: Buffer.from(fixtureBytes).toString('base64'),
              html_url: 'https://github.com/gsaidheeraj/test-repo/blob/main/data/wealth-tracker.xlsx'
            })
          });
        }
        if (/\/contents\/data\/wealth-tracker\.xlsx/.test(url) && method === 'PUT') {
          runtimePuts++;
          runtimeSha = `sha_pages_next_${runtimePuts}`;
          return route.fulfill({
            status: 200, contentType: 'application/json',
            body: JSON.stringify({
              content: { sha: runtimeSha, size: fixtureBytes.length, html_url: 'https://github.com/gsaidheeraj/test-repo/blob/main/data/wealth-tracker.xlsx' },
              commit: { sha: `commit_pages_${runtimePuts}` }
            })
          });
        }
        return route.fulfill({ status: 404, contentType: 'application/json', body: JSON.stringify({ message: 'Not found: ' + url }) });
      });

      await freshPage.goto(server.url, { waitUntil: 'networkidle' });
      assert.ok(await freshPage.isVisible('#auth-gate'), 'Fresh device starts at access-key gate');
      assert.equal(await freshPage.locator('#btn-setup').count(), 0, 'Manual GitHub Sync button must be gone');
      await freshPage.fill('#gate-key-input', 'DL-5A30D5-39970D-4D48F1');
      await freshPage.click('#btn-gate-unlock');
      await freshPage.waitForFunction(() => !document.getElementById('app-header').classList.contains('hidden'), null, { timeout: 10000 });
      await freshPage.waitForFunction(() => document.getElementById('connection-label').textContent === 'Connected', null, { timeout: 15000 });
      assert.equal(runtimeAuth, 'Bearer github_pat_runtime_secret_123', 'Runtime config token must be used directly with GitHub API');
      assert.ok(runtimeUserGets >= 1, 'GitHub /user should be called to verify the runtime token');
      assert.ok(runtimeWorkbookGets >= 1, 'Workbook should auto-load from GitHub after unlock');
      assert.ok(runtimePuts >= 1, 'Access-log sync should PUT the workbook after unlock');
      assert.ok(!(await freshPage.isVisible('#setup-modal')), 'Setup modal must not open when runtime config is present');
      assert.ok(await freshPage.isVisible('#app-main'), 'Main app should be visible after unlock');
      assert.equal(freshErrors.length, 0, `Fresh device errors:\n${freshErrors.join('\n')}`);
      await freshContext.close();
      console.log('✓ New-device static Pages flow auto-connects from deployment secrets after unlock (no PAT prompt)');
    } finally {
      fs.rmSync(runtimeDir, { recursive: true, force: true });
    }
  }

  console.log('\nALL E2E CHECKS PASSED WITH 0 ERRORS!');
} finally {
  await browser.close();
  await server.close();
}
