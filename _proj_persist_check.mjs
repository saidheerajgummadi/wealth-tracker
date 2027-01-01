import { chromium } from 'playwright-core';

const exe = process.env.CHROME_PATH || 'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe';
const browser = await chromium.launch({ executablePath: exe, headless: true });
const page = await browser.newPage();
page.on('pageerror', e => console.log('PAGEERROR:', e.message));
page.on('console', m => { if (m.type() === 'error') console.log('CONSOLE:', m.text().slice(0, 300)); });

const unlock = async () => {
  await page.goto('file:///C:/Users/saidh/Documents/GitHub/wealth-tracker/index.html');
  await page.waitForSelector('#gate-key-input', { timeout: 15000 });
  await page.fill('#gate-key-input', 'WT-ADMIN-B28F-FE63-950F');
  await page.click('#btn-gate-unlock, button[type="submit"]');
  await page.waitForTimeout(3500);
};

await unlock();
await page.click('[data-tab="projection"]');
await page.waitForTimeout(1500);

const snap = () => page.evaluate(() => ({
  assets: [...document.querySelectorAll('#proj-asset-body tr[data-key]')].map(tr => ({
    key: tr.dataset.key,
    label: tr.querySelector('td')?.innerText,
    value: tr.querySelectorAll('td')[1]?.innerText,
    ret: tr.querySelector('input[data-aret]')?.value,
    fv: tr.querySelector('.proj-fv')?.innerText,
  })),
  months: [...document.querySelectorAll('#proj-ledger-body tr.proj-month-row')].map(tr => ({
    month: tr.dataset.month,
    text: tr.innerText.replace(/\n/g, ' | ').slice(0, 120),
  })),
  openPanels: document.querySelectorAll('tr.proj-month-panel').length,
  fyHeaders: [...document.querySelectorAll('#proj-ledger-body tr.proj-fy')].map(tr => tr.innerText.replace(/\n/g, ' ').slice(0, 100)),
  kpi: document.getElementById('proj-kpi-cards')?.innerText?.slice(0, 250),
}));

console.log('INITIAL:', JSON.stringify(await snap(), null, 1));

// 1. Add a month — panel should auto-open
await page.fill('#proj-month-input', '2026-04');
await page.click('[data-action="proj-month-add"]');
await page.waitForTimeout(1500);
let s = await snap();
console.log('AFTER ADD — openPanels:', s.openPanels, 'months:', JSON.stringify(s.months));

// 2. Fill income/expense + invested per asset class, save
await page.evaluate(() => {
  const panel = document.querySelector('tr.proj-month-panel');
  if (!panel) return 'NO PANEL';
  panel.querySelector('input[data-mfield="income"]').value = '300000';
  panel.querySelector('input[data-mfield="expense"]').value = '150000';
  panel.querySelectorAll('input[data-mfield="invested"]').forEach(el => {
    el.value = el.dataset.akey === 'mf' ? '25000' : (el.dataset.akey === 'ppf' ? '10000' : '0');
  });
  return 'FILLED';
}).then(r => console.log('PANEL FILL:', r));
await page.waitForTimeout(300);
await page.click('tr.proj-month-panel [data-action="proj-month-save"]');
await page.waitForTimeout(1500);
s = await snap();
console.log('AFTER SAVE — months:', JSON.stringify(s.months), 'FY:', JSON.stringify(s.fyHeaders));
console.log('KPI:', s.kpi.slice(0, 220));

// 3. Reload — verify persistence
await unlock();
await page.click('[data-tab="projection"]');
await page.waitForTimeout(1500);
s = await snap();
console.log('RELOADED MONTHS:', JSON.stringify(s.months));
console.log('RELOADED FY:', JSON.stringify(s.fyHeaders));
console.log('RELOADED ASSET FV sample:', JSON.stringify(s.assets.slice(0, 3)));

// 4. Reopen month, edit income, save
await page.click('#proj-ledger-body tr.proj-month-row[data-month="2026-04"]');
await page.waitForTimeout(500);
const panelOpen = await page.evaluate(() => !!document.querySelector('tr.proj-month-panel[data-month="2026-04"]'));
console.log('PANEL REOPENED:', panelOpen);
if (panelOpen) {
  await page.evaluate(() => {
    document.querySelector('tr.proj-month-panel[data-month="2026-04"] input[data-mfield="income"]').value = '350000';
  });
  await page.click('tr.proj-month-panel[data-month="2026-04"] [data-action="proj-month-save"]');
  await page.waitForTimeout(1200);
  s = await snap();
  console.log('MONTH AFTER EDIT:', JSON.stringify(s.months[0]));
}

// 5. Delete the month
await page.click('#proj-ledger-body tr.proj-month-row[data-month="2026-04"]');
await page.waitForTimeout(400);
await page.click('tr.proj-month-panel[data-month="2026-04"] [data-action="delete"]');
await page.waitForTimeout(500);
const modalVisible = await page.evaluate(() => {
  const m = document.getElementById('delete-modal');
  return m && !m.classList.contains('hidden');
});
console.log('DELETE MODAL:', modalVisible);
if (modalVisible) {
  await page.click('#btn-confirm-delete');
  await page.waitForTimeout(1200);
}
s = await snap();
console.log('MONTHS AFTER DELETE:', s.months.length);

await browser.close();
