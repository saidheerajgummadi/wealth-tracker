import ExcelJS from 'exceljs';
import fs from 'node:fs';
import { buildWorkbook, parseWorkbook, buildWorkbookBuffer } from '../assets/js/workbook.js';
import { createInitialWork, parsedToWork, buildImportData, applyOperation } from '../assets/js/mutations.js';

const legacyBuf = fs.readFileSync('tests/fixtures/legacy-export.xlsx');
const parsed = await parseWorkbook(ExcelJS, legacyBuf);
console.log('legacy present:', parsed.presentSheets.join(', '));
console.log('legacy ledgers:', Object.fromEntries(Object.entries(parsed.ledgers).map(([k,v]) => [k, v.length])));
console.log('legacy lists:', Object.fromEntries(Object.entries(parsed.lists).map(([k,v]) => [k, v.length])));
const sums = (arr, f) => arr.reduce((s, x) => s + Number(x[f] || 0), 0);
console.log('income total', sums(parsed.ledgers.income, 'amount'), 'expenses', sums(parsed.ledgers.expenses, 'amount'), 'invested', sums(parsed.ledgers.investments, 'invested'), 'current', sums(parsed.ledgers.investments, 'current'));
console.log('sample income', parsed.ledgers.income[0]);
console.log('sample investment', parsed.ledgers.investments[0]);

const base = createInitialWork();
const work = parsedToWork(parsed, base);
console.log('merged liabilities', work.liabilities.length, work.liabilityPayments.length, 'lists owners', work.lists.owners, 'events', work.lists.marriageEvents.length);

const buf = await buildWorkbookBuffer(ExcelJS, work);
console.log('built bytes', buf.byteLength ?? buf.length);
const reparsed = await parseWorkbook(ExcelJS, buf);
console.log('reparsed present:', reparsed.presentSheets.join(', '));
const work2 = parsedToWork(reparsed, createInitialWork());
console.log('roundtrip income', work2.income.length, 'sum', sums(work2.income, 'amount'), 'lists keys', Object.keys(work2.lists).length, 'liab', work2.liabilities.length);
console.log('roundtrip entry ids stable?', work2.income[0].id === work.income[0].id, 'first inv', work2.investments[0].id === work.investments[0].id);

// check sheet names + headers + hidden
const wb = buildWorkbook(ExcelJS, work);
console.log('sheets:', wb.worksheets.map(s => s.name).join(' | '));
const wsInv = wb.getWorksheet('Investments');
console.log('Investments headers:', wsInv.getRow(1).values.slice(1).join(' | '));
console.log('Entry ID hidden:', wsInv.getColumn(13).hidden);
const wsDash = wb.getWorksheet('Dashboard');
console.log('Dashboard A5:', JSON.stringify(wsDash.getCell('A5').value), 'C5:', JSON.stringify(wsDash.getCell('C5').value));
