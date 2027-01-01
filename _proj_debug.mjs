import { chromium } from 'playwright-core';
const browser = await chromium.launch({ executablePath: 'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe', headless: true });
const page = await browser.newPage();
page.on('pageerror', e => console.log('PAGEERROR:', e.message));
await page.goto('file:///C:/Users/saidh/Documents/GitHub/wealth-tracker/index.html');
await page.waitForSelector('#gate-key-input', { timeout: 15000 });
await page.fill('#gate-key-input', 'WT-ADMIN-B28F-FE63-950F');
await page.click('#btn-gate-unlock, button[type="submit"]');
await page.waitForTimeout(3500);
await page.click('[data-tab="projection"]');
await page.waitForTimeout(1200);
await page.fill('#proj-month-input', '2026-04');
await page.click('[data-action="proj-month-add"]');
await page.waitForTimeout(1200);
const r = await page.evaluate(() => {
  const row = document.querySelector('#proj-ledger-body tr.proj-month-row');
  return {
    matches: row.matches('.proj-month-row'),
    closestSelf: row.closest('.proj-month-row') === row,
    datasetMonth: row.dataset.month,
    outerStart: row.outerHTML.slice(0, 200),
  };
});
console.log(JSON.stringify(r, null, 1));
await browser.close();
