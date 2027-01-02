import { chromium } from 'playwright-core';

const exe = process.env.CHROME_PATH || 'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe';
const browser = await chromium.launch({ executablePath: exe, headless: true });
const page = await browser.newPage();
page.on('pageerror', e => console.log('PAGEERROR:', e.message));
page.on('console', m => { if (m.type() === 'error') console.log('CONSOLE:', m.text()); });

await page.goto('file:///C:/Users/saidh/Documents/GitHub/wealth-tracker/index.html');
await page.waitForSelector('#gate-key-input', { timeout: 15000 });
await page.fill('#gate-key-input', 'WT-ADMIN-B28F-FE63-950F');
await page.click('#btn-gate-unlock, button[type="submit"]');
await page.waitForSelector('#app-main:not(.hidden), main:not(.hidden)', { timeout: 20000 }).catch(() => {});
await page.waitForTimeout(3000);

// Go to Future Plans tab
await page.click('[data-tab="plans"]');
await page.waitForTimeout(800);

const info = await page.evaluate(() => {
  const rows = [...document.querySelectorAll('#plan-table-body tr')];
  return {
    rowCount: rows.length,
    firstCells: rows.slice(0, 5).map(r => r.querySelector('td')?.innerText?.slice(0, 80)),
    kpi: document.getElementById('plan-kpi-cards')?.innerText?.slice(0, 300),
    vehicleSummary: document.getElementById('plan-vehicle-summary')?.innerText?.slice(0, 300),
    hasChevron: !!document.querySelector('#plan-table-body [data-action="toggle-portfolio"]'),
  };
});
console.log('PLANS:', JSON.stringify(info, null, 1));

// Expand first plan if chevron exists
const chevron = await page.$('#plan-table-body [data-action="toggle-portfolio"]');
if (chevron) {
  await chevron.click();
  await page.waitForTimeout(600);
  const panel = await page.evaluate(() => {
    const td = document.querySelector('#plan-table-body td[colspan="10"]');
    return td ? td.innerText.slice(0, 1200) : 'NO PANEL';
  });
  console.log('PANEL:', panel);
  const addInputs = await page.evaluate(() => ({
    month: !!document.querySelector('[data-add="date"]'),
    amount: !!document.querySelector('[data-add="amount"]'),
    vehicle: !!document.querySelector('[data-add="vehicle"]'),
    addBtn: !!document.querySelector('[data-action="plan-node-add"]'),
  }));
  console.log('ADD INPUTS:', JSON.stringify(addInputs));
} else {
  console.log('NO CHEVRON FOUND');
}

await browser.close();
