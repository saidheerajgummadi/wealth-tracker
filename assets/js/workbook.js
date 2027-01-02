// ---------------------------------------------------------------------------
// Excel workbook builder + parser (the .xlsx file IS the database).
//
// buildWorkbook(ExcelJS, work)  -> plaintext ExcelJS.Workbook with:
//   Dashboard (formula summary), 8 ledger sheets, Categories & Lists,
//   Access Log and Audit Log.
// buildWorkbookBuffer(ExcelJS, work) -> encrypted .xlsx bytes for storage
//   (non-log sheet cells are AES-GCM encoded; Access Log / Audit Log stay
//   plaintext). Pass { encrypted: false } to build a decoded download.
// parseWorkbook(ExcelJS, bytes) -> { ledgers, lists, accessLog, auditLog, presentSheets }
//   Decrypts encoded cells transparently and still reads legacy plaintext
//   workbooks. Understands the flat v2 layout and the legacy Google Sheets
//   export layout (headers at row 13/19/16, extra Month/Year columns,
//   Categories row 4).
// ---------------------------------------------------------------------------

import { APP_VERSION, DEFAULT_LISTS, LIST_KEYS, LIST_META } from './config.js';
import { LEDGER_CONFIG } from './mutations.js';
import {
  computeOverview, hashString, investmentPhase, loanDirectionLabel, normalizeMonthValue, normalizeFY, round2, toDateOnly, toIsoTimestamp
} from './utils.js';

export class InvalidWorkbookError extends Error {
  constructor(message) {
    super(message);
    this.name = 'InvalidWorkbookError';
    this.code = 'INVALID_WORKBOOK';
  }
}

export const WORKSHEET_NAMES = {
  dashboard: 'Dashboard',
  income: 'Income',
  expenses: 'Expenses',
  marriageExpenses: 'Marriage Expenses',
  preMarriageAssets: 'Pre-Marriage Assets',
  postMarriageAssets: 'Post-Marriage Assets',
  realEstateAssets: 'Real Estate Assets',
  investments: 'Investments', // legacy single-tab layout, still parsed for old workbooks
  loans: 'Loans',
  loanPayments: 'Loan Payments',
  liabilities: 'Liabilities',
  liabilityPayments: 'Liability Payments',
  futurePlans: 'Future Plans',
  wealthProjection: 'Wealth 2050',
  categories: 'Categories & Lists',
  accessLog: 'Access Log',
  auditLog: 'Audit Log'
};

export const INVESTMENT_SHEET_NAMES = {
  'Pre-Marriage': WORKSHEET_NAMES.preMarriageAssets,
  'Post-Marriage': WORKSHEET_NAMES.postMarriageAssets,
  'Real Estate': WORKSHEET_NAMES.realEstateAssets
};

// ---------- Cell encryption for the stored workbook ---------------------------
// The workbook in the repo/site stores every non-empty cell of the data sheets
// as an AES-GCM token (WTENC1:<base64(iv + ciphertext)>). Access Log and Audit
// Log are intentionally stored in plaintext. The key ships with the app so the
// browser can decrypt transparently on load; this protects against casual cell
// inspection, not against someone reading the app source.
export const ENCRYPTED_CELL_PREFIX = 'WTENC1:';
const PLAIN_LOG_SHEET_NAMES = new Set([
  WORKSHEET_NAMES.accessLog.trim().toLowerCase(),
  WORKSHEET_NAMES.auditLog.trim().toLowerCase()
]);
const WORKBOOK_CELL_KEY_TEXT = 'DLS-WEALTH-TRACKER-CELL-KEY-V1!!';
const WORKBOOK_CELL_KEY_BYTES = new TextEncoder().encode(WORKBOOK_CELL_KEY_TEXT);
let workbookCellKeyPromise = null;

function getWorkbookCellKey() {
  const cryptoObj = globalThis.crypto;
  if (!cryptoObj || !cryptoObj.subtle) {
    return Promise.reject(new Error('Web Crypto is unavailable in this environment.'));
  }
  if (!workbookCellKeyPromise) {
    workbookCellKeyPromise = cryptoObj.subtle.importKey(
      'raw', WORKBOOK_CELL_KEY_BYTES, { name: 'AES-GCM' }, false, ['encrypt', 'decrypt']
    );
  }
  return workbookCellKeyPromise;
}

function encodingBytesToBase64(bytes) {
  if (typeof Buffer !== 'undefined') return Buffer.from(bytes).toString('base64');
  let binary = '';
  for (let i = 0; i < bytes.length; i += 0x8000) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  }
  return btoa(binary);
}

function encodingBase64ToBytes(text) {
  const clean = String(text || '').replace(/\s+/g, '');
  if (typeof Buffer !== 'undefined') return new Uint8Array(Buffer.from(clean, 'base64'));
  const binary = atob(clean);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) out[i] = binary.charCodeAt(i);
  return out;
}

function cellTextForEncryption(value) {
  if (value == null) return '';
  if (typeof value === 'string') return value;
  if (typeof value === 'number' || typeof value === 'boolean') return String(value);
  if (value instanceof Date) return value.toISOString();
  if (typeof value === 'object') {
    if (Array.isArray(value.richText)) return value.richText.map(part => part.text || '').join('');
    if ('formula' in value || 'sharedFormula' in value) {
      const result = unwrapCell(value);
      if (result !== '') return String(result);
      return `=${String(value.formula || value.sharedFormula || '')}`;
    }
    if ('error' in value) return String(value.error ?? '');
    if ('text' in value) return String(value.text ?? '');
    if ('result' in value) return cellTextForEncryption(value.result);
  }
  return String(value);
}

async function encryptCellText(text, key) {
  const iv = new Uint8Array(12);
  globalThis.crypto.getRandomValues(iv);
  const cipher = await globalThis.crypto.subtle.encrypt(
    { name: 'AES-GCM', iv }, key, new TextEncoder().encode(text)
  );
  const combined = new Uint8Array(iv.length + cipher.byteLength);
  combined.set(iv, 0);
  combined.set(new Uint8Array(cipher), iv.length);
  return ENCRYPTED_CELL_PREFIX + encodingBytesToBase64(combined);
}

async function decryptCellText(token, key) {
  const raw = encodingBase64ToBytes(token.slice(ENCRYPTED_CELL_PREFIX.length));
  if (raw.length < 12 + 16) throw new Error('encrypted cell payload is truncated');
  const iv = raw.slice(0, 12);
  const cipher = raw.slice(12);
  const plain = await globalThis.crypto.subtle.decrypt({ name: 'AES-GCM', iv }, key, cipher);
  return new TextDecoder().decode(plain);
}

async function encryptWorksheetCells(ws) {
  const cells = [];
  ws.eachRow({ includeEmpty: false }, row => {
    row.eachCell({ includeEmpty: false }, cell => {
      const text = cellTextForEncryption(cell.value);
      if (text !== '') cells.push({ cell, text });
    });
  });
  if (!cells.length) return;
  const key = await getWorkbookCellKey();
  const tokens = await Promise.all(cells.map(item => encryptCellText(item.text, key)));
  cells.forEach((item, i) => { item.cell.value = tokens[i]; });
}

async function decryptWorksheetCells(ws) {
  const cells = [];
  ws.eachRow({ includeEmpty: false }, row => {
    row.eachCell({ includeEmpty: false }, cell => {
      if (typeof cell.value === 'string' && cell.value.startsWith(ENCRYPTED_CELL_PREFIX)) {
        cells.push(cell);
      }
    });
  });
  if (!cells.length) return;
  const key = await getWorkbookCellKey();
  const plain = await Promise.all(cells.map(cell => decryptCellText(cell.value, key)));
  cells.forEach((cell, i) => { cell.value = plain[i]; });
}

async function encryptWorkbookCells(wb) {
  for (const ws of wb.worksheets) {
    if (PLAIN_LOG_SHEET_NAMES.has(String(ws.name || '').trim().toLowerCase())) continue;
    await encryptWorksheetCells(ws);
  }
}

async function decryptWorkbookCells(wb) {
  try {
    for (const ws of wb.worksheets) {
      if (PLAIN_LOG_SHEET_NAMES.has(String(ws.name || '').trim().toLowerCase())) continue;
      await decryptWorksheetCells(ws);
    }
  } catch (err) {
    throw new InvalidWorkbookError(
      `Encrypted workbook cells could not be decoded — it may be corrupted or built with a different key. (${(err && err.message) || 'decryption error'})`
    );
  }
}

const AUDIT_COLS = [
  { header: 'Updated By', field: 'updatedBy', type: 'string', width: 26 },
  { header: 'Updated At', field: 'updatedAt', type: 'timestamp', width: 22 }
];
const ENTRY_ID_COL = { header: 'Entry ID', field: 'id', type: 'id', width: 26, hidden: true };

const INVESTMENT_COLUMNS = [
  { header: 'Date', field: 'date', type: 'date', width: 12 },
  { header: 'Asset Name/Instrument', field: 'asset', type: 'string', width: 28 },
  { header: 'Platform/Broker', field: 'platform', type: 'string', width: 18 },
  { header: 'Owner', field: 'owner', type: 'string', width: 11 },
  { header: 'CorpusIQ Category', field: 'category', type: 'string', width: 22 },
  { header: 'Transaction Type', field: 'type', type: 'string', width: 18 },
  { header: 'Invested Amount (INR)', field: 'invested', type: 'money', width: 18 },
  { header: 'Current Value (INR)', field: 'current', type: 'money', width: 18 },
  { header: 'Notes', field: 'notes', type: 'string', width: 38 },
  ...AUDIT_COLS,
  { header: 'Phase', field: 'phase', type: 'string', width: 16 },
  ENTRY_ID_COL
];

// Legacy single "Investments" tab used by older workbooks. Kept for parsing
// and import compatibility; new workbooks save Pre-Marriage, Post-Marriage
// and Real Estate assets into three separate tabs.
const LEGACY_INVESTMENT_SHEET_SPEC = {
  sheetName: WORKSHEET_NAMES.investments,
  ledger: 'investments',
  tabColor: 'FF6366F1',
  columns: INVESTMENT_COLUMNS
};

// Column order is the contract with parseWorkbook() and the Dashboard formulas.
export const LEDGER_SHEET_SPECS = [
  {
    sheetName: 'Income', ledger: 'income', tabColor: 'FF10B981',
    columns: [
      { header: 'Date', field: 'date', type: 'date', width: 12 },
      { header: 'Owner', field: 'owner', type: 'string', width: 12 },
      { header: 'Source', field: 'source', type: 'string', width: 16 },
      { header: 'Description', field: 'description', type: 'string', width: 34 },
      { header: 'Amount (INR)', field: 'amount', type: 'money', width: 15 },
      { header: 'Notes', field: 'notes', type: 'string', width: 34 },
      ...AUDIT_COLS, ENTRY_ID_COL
    ]
  },
  {
    sheetName: 'Expenses', ledger: 'expenses', tabColor: 'FFF59E0B',
    columns: [
      { header: 'Date', field: 'date', type: 'date', width: 12 },
      { header: 'Tier', field: 'tier', type: 'string', width: 10 },
      { header: 'Category', field: 'category', type: 'string', width: 14 },
      { header: 'Sub-Category/Item', field: 'item', type: 'string', width: 30 },
      { header: 'Paid By', field: 'owner', type: 'string', width: 12 },
      { header: 'Amount (INR)', field: 'amount', type: 'money', width: 15 },
      { header: 'Payment Mode', field: 'mode', type: 'string', width: 18 },
      { header: 'Notes', field: 'notes', type: 'string', width: 30 },
      ...AUDIT_COLS, ENTRY_ID_COL
    ]
  },
  {
    sheetName: 'Marriage Expenses', ledger: 'marriageExpenses', tabColor: 'FFF43F5E',
    columns: [
      { header: 'Date', field: 'date', type: 'date', width: 12 },
      { header: 'Whose Expense', field: 'whoseExpense', type: 'string', width: 13 },
      { header: 'Event', field: 'event', type: 'string', width: 12 },
      { header: 'What Expense', field: 'type', type: 'string', width: 20 },
      { header: 'Brief Description', field: 'description', type: 'string', width: 32 },
      { header: 'Paid By', field: 'paidBy', type: 'string', width: 11 },
      { header: 'Amount (INR)', field: 'amount', type: 'money', width: 15 },
      { header: 'Dheeraj Share (INR)', field: 'dheerajShare', type: 'money', width: 17 },
      { header: 'Lasya Share (INR)', field: 'lasyaShare', type: 'money', width: 17 },
      { header: 'Notes', field: 'notes', type: 'string', width: 28 },
      ...AUDIT_COLS, ENTRY_ID_COL
    ]
  },
  {
    sheetName: WORKSHEET_NAMES.preMarriageAssets, ledger: 'investments', sheetPhase: 'Pre-Marriage', tabColor: 'FFF59E0B',
    columns: INVESTMENT_COLUMNS
  },
  {
    sheetName: WORKSHEET_NAMES.postMarriageAssets, ledger: 'investments', sheetPhase: 'Post-Marriage', tabColor: 'FF6366F1',
    columns: INVESTMENT_COLUMNS
  },
  {
    sheetName: WORKSHEET_NAMES.realEstateAssets, ledger: 'investments', sheetPhase: 'Real Estate', tabColor: 'FF0D9488',
    columns: INVESTMENT_COLUMNS
  },
  {
    sheetName: 'Loans', ledger: 'loans', tabColor: 'FF14B8A6',
    columns: [
      { header: 'Loan ID', field: 'id', type: 'id', width: 22 },
      { header: 'Loan Name', field: 'name', type: 'string', width: 26 },
      { header: 'Direction', field: 'direction', type: 'string', width: 10 },
      { header: 'Counterparty', field: 'counterparty', type: 'string', width: 20 },
      { header: 'Owner', field: 'owner', type: 'string', width: 12 },
      { header: 'Principal (INR)', field: 'principal', type: 'money', width: 16 },
      { header: 'Interest Rate (%)', field: 'rate', type: 'rate', width: 13 },
      { header: 'EMI (INR)', field: 'emi', type: 'money', width: 14 },
      { header: 'Start Date', field: 'startDate', type: 'date', width: 12 },
      { header: 'Tenure (Months)', field: 'tenure', type: 'tenure', width: 13 },
      { header: 'Notes', field: 'notes', type: 'string', width: 28 },
      ...AUDIT_COLS
    ]
  },
  {
    sheetName: 'Loan Payments', ledger: 'loanPayments', tabColor: 'FF0D9488',
    columns: [
      { header: 'Date', field: 'date', type: 'date', width: 12 },
      { header: 'Loan ID', field: 'loanId', type: 'string', width: 22 },
      { header: 'Loan Name', field: 'loanName', type: 'string', width: 24 },
      { header: 'Amount (INR)', field: 'amount', type: 'money', width: 15 },
      { header: 'Principal Portion (INR)', field: 'principal', type: 'money', width: 18 },
      { header: 'Interest Portion (INR)', field: 'interest', type: 'money', width: 18 },
      { header: 'Payment Mode', field: 'mode', type: 'string', width: 18 },
      { header: 'Paid By', field: 'paidBy', type: 'string', width: 15 },
      { header: 'Notes', field: 'notes', type: 'string', width: 28 },
      ...AUDIT_COLS, ENTRY_ID_COL
    ]
  },
  {
    sheetName: 'Liabilities', ledger: 'liabilities', tabColor: 'FFE11D48',
    columns: [
      { header: 'Liability ID', field: 'id', type: 'id', width: 20 },
      { header: 'Liability Name', field: 'name', type: 'string', width: 24 },
      { header: 'Type', field: 'type', type: 'string', width: 14 },
      { header: 'Lender', field: 'lender', type: 'string', width: 18 },
      { header: 'Owner', field: 'owner', type: 'string', width: 12 },
      { header: 'Outstanding (INR)', field: 'outstanding', type: 'money', width: 18 },
      { header: 'As Of', field: 'asOf', type: 'month', width: 12 },
      { header: 'Notes', field: 'notes', type: 'string', width: 28 },
      ...AUDIT_COLS
    ]
  },
  {
    sheetName: 'Liability Payments', ledger: 'liabilityPayments', tabColor: 'FFBE123C',
    columns: [
      { header: 'Payment ID', field: 'id', type: 'id', width: 20 },
      { header: 'Liability ID', field: 'liabilityId', type: 'string', width: 20 },
      { header: 'Liability Name', field: 'liabilityName', type: 'string', width: 22 },
      { header: 'Fiscal Year', field: 'fy', type: 'fy', width: 12 },
      { header: 'Principal Component (INR)', field: 'principal', type: 'money', width: 19 },
      { header: 'Interest Component (INR)', field: 'interest', type: 'money', width: 19 },
      { header: 'Notes', field: 'notes', type: 'string', width: 28 },
      ...AUDIT_COLS
    ]
  },
  {
    sheetName: WORKSHEET_NAMES.futurePlans, ledger: 'futurePlans', tabColor: 'FF7C3AED',
    columns: [
      { header: 'Plan Name', field: 'name', type: 'string', width: 26 },
      { header: 'Owner', field: 'owner', type: 'string', width: 12 },
      { header: 'Budget (INR)', field: 'budget', type: 'money', width: 16 },
      { header: 'Saved (INR)', field: 'saved', type: 'money', width: 16 },
      { header: 'Monthly Savings (INR)', field: 'monthlySavings', type: 'money', width: 20 },
      { header: 'Savings Start', field: 'savingsStart', type: 'text', width: 14 },
      { header: 'Target Date', field: 'targetDate', type: 'date', width: 13 },
      { header: 'Savings Breakdown', field: 'savings', type: 'string', width: 48 },
      { header: 'Notes', field: 'notes', type: 'string', width: 30 },
      ...AUDIT_COLS, ENTRY_ID_COL
    ]
  },
  {
    sheetName: WORKSHEET_NAMES.wealthProjection, ledger: 'wealthProjection', tabColor: 'FF0EA5E9',
    columns: [
      { header: 'Name', field: 'name', type: 'string', width: 22 },
      { header: 'Config', field: 'config', type: 'string', width: 90 },
      { header: 'Notes', field: 'notes', type: 'string', width: 30 },
      ...AUDIT_COLS, ENTRY_ID_COL
    ]
  }
];

export const ACCESS_LOG_COLUMNS = [
  { header: 'Session ID', field: 'sessionId', type: 'string', width: 28 },
  { header: 'User', field: 'user', type: 'string', width: 18 },
  { header: 'Email', field: 'email', type: 'string', width: 32 },
  { header: 'Login At', field: 'loginAt', type: 'timestamp', width: 23 },
  { header: 'Last Seen At', field: 'lastSeenAt', type: 'timestamp', width: 23 },
  { header: 'Time Spent', field: 'timeSpent', type: 'string', width: 14 },
  { header: 'Time Spent (Minutes)', field: 'timeSpentMinutes', type: 'minutes', width: 20 },
  { header: 'Status', field: 'status', type: 'string', width: 11 }
];

export const AUDIT_LOG_COLUMNS = [
  { header: 'Timestamp', field: 'timestamp', type: 'timestamp', width: 23 },
  { header: 'User', field: 'user', type: 'string', width: 16 },
  { header: 'Email', field: 'email', type: 'string', width: 30 },
  { header: 'Action', field: 'action', type: 'string', width: 24 },
  { header: 'Ledger', field: 'ledger', type: 'string', width: 20 },
  { header: 'Entry ID', field: 'entryId', type: 'string', width: 24 },
  { header: 'Description', field: 'description', type: 'string', width: 60 },
  { header: 'Details', field: 'details', type: 'string', width: 50 },
  { header: 'Event ID', field: 'eventId', type: 'id', width: 26, hidden: true }
];

// ---------- Header aliases (normalised: lowercase alphanumerics only) --------
const LEDGER_ALIASES = {
  income: {
    date: 'date', owner: 'owner', source: 'source', description: 'description',
    amountinr: 'amount', amount: 'amount', notes: 'notes',
    updatedby: 'updatedBy', updatedat: 'updatedAt', entryid: 'id'
  },
  expenses: {
    date: 'date', tier: 'tier', category: 'category',
    subcategoryitem: 'item', item: 'item', paidby: 'owner', owner: 'owner',
    amountinr: 'amount', amount: 'amount', paymentmode: 'mode', mode: 'mode', notes: 'notes',
    updatedby: 'updatedBy', updatedat: 'updatedAt', entryid: 'id'
  },
  marriageExpenses: {
    date: 'date', whoseexpense: 'whoseExpense', event: 'event',
    whatexpense: 'type', type: 'type', briefdescription: 'description', description: 'description',
    paidby: 'paidBy', amountinr: 'amount', amount: 'amount',
    dheerajshareinr: 'dheerajShare', dheerajshare: 'dheerajShare',
    lasyashareinr: 'lasyaShare', lasyashare: 'lasyaShare', notes: 'notes',
    updatedby: 'updatedBy', updatedat: 'updatedAt', entryid: 'id'
  },
  investments: {
    date: 'date', assetnameinstrument: 'asset', asset: 'asset',
    platformbroker: 'platform', platform: 'platform', owner: 'owner',
    corpusiqcategory: 'category', category: 'category',
    transactiontype: 'type', type: 'type',
    investedamountinr: 'invested', investedamount: 'invested', invested: 'invested',
    currentvalueinr: 'current', currentvalue: 'current', current: 'current', notes: 'notes',
    updatedby: 'updatedBy', updatedat: 'updatedAt', phase: 'phase', entryid: 'id'
  },
  loans: {
    loanid: 'id', id: 'id', loanname: 'name', name: 'name', direction: 'direction',
    counterparty: 'counterparty', owner: 'owner',
    principalinr: 'principal', principal: 'principal',
    interestrate: 'rate', rate: 'rate', emiinr: 'emi', emi: 'emi',
    startdate: 'startDate', tenuremonths: 'tenure', tenure: 'tenure', notes: 'notes',
    updatedby: 'updatedBy', updatedat: 'updatedAt'
  },
  loanPayments: {
    date: 'date', loanid: 'loanId', loanname: 'loanName',
    amountinr: 'amount', amount: 'amount',
    principalportioninr: 'principal', principalportion: 'principal', principal: 'principal',
    interestportioninr: 'interest', interestportion: 'interest', interest: 'interest',
    paymentmode: 'mode', mode: 'mode', paidby: 'paidBy', notes: 'notes',
    updatedby: 'updatedBy', updatedat: 'updatedAt', entryid: 'id'
  },
  liabilities: {
    liabilityid: 'id', id: 'id', liabilityname: 'name', name: 'name', type: 'type',
    lender: 'lender', owner: 'owner',
    outstandinginr: 'outstanding', outstanding: 'outstanding',
    asof: 'asOf', notes: 'notes', updatedby: 'updatedBy', updatedat: 'updatedAt'
  },
  liabilityPayments: {
    paymentid: 'id', id: 'id', liabilityid: 'liabilityId', liabilityname: 'liabilityName',
    fiscalyear: 'fy', fy: 'fy',
    principalcomponentinr: 'principal', principalcomponent: 'principal', principal: 'principal',
    interestcomponentinr: 'interest', interestcomponent: 'interest', interest: 'interest',
    notes: 'notes', updatedby: 'updatedBy', updatedat: 'updatedAt'
  },
  futurePlans: {
    planname: 'name', name: 'name', owner: 'owner',
    budgetinr: 'budget', budget: 'budget',
    savedinr: 'saved', saved: 'saved', monthlysavingsinr: 'monthlySavings', monthlysavings: 'monthlySavings', monthlysip: 'monthlySavings',
    savingsstart: 'savingsStart', savingsfrom: 'savingsStart', savingsmonth: 'savingsStart',
    targetdate: 'targetDate',
    savingsbreakdown: 'savings', howsaved: 'savings', savings: 'savings',
    notes: 'notes', updatedby: 'updatedBy', updatedat: 'updatedAt', entryid: 'id'
  },
  wealthProjection: {
    name: 'name', config: 'config', projectionconfig: 'config', projconfig: 'config',
    notes: 'notes', updatedby: 'updatedBy', updatedat: 'updatedAt', entryid: 'id'
  }
};

const ACCESS_ALIASES = {
  sessionid: 'sessionId', user: 'user', email: 'email', loginat: 'loginAt', lastseenat: 'lastSeenAt',
  timespent: 'timeSpent', timespentminutes: 'timeSpentMinutes', status: 'status'
};

const AUDIT_ALIASES = {
  timestamp: 'timestamp', user: 'user', email: 'email', action: 'action', ledger: 'ledger',
  entryid: 'entryId', description: 'description', details: 'details', eventid: 'eventId'
};

const CATEGORY_ALIASES = {
  corpusiqinvestmentcategories: 'corpusCategories',
  corpusiqcategories: 'corpusCategories',
  investmentcategories: 'corpusCategories',
  expensetiers: 'expenseTiers',
  expensecategories: 'expenseCategories',
  incomesources: 'incomeSources',
  owners: 'owners',
  marriagewhoseexpense: 'marriageSides',
  whoseexpense: 'marriageSides',
  marriageevents: 'marriageEvents',
  marriagewhatexpense: 'marriageExpenseTypes',
  whatexpense: 'marriageExpenseTypes',
  marriagewhopaid: 'marriagePayers',
  whopaid: 'marriagePayers',
  savingsvehicles: 'savingsVehicles',
  howsaved: 'savingsVehicles',
  savingsvehicleshow: 'savingsVehicles'
};

// ---------- Small helpers ----------------------------------------------------
function colLetter(index) {
  let n = index;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function normalizeHeader(text) {
  return String(text ?? '')
    .normalize('NFKD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/&/g, 'and')
    .replace(/[^a-z0-9]/g, '');
}

function unwrapCell(value) {
  if (value == null) return '';
  if (value instanceof Date) return value;
  if (typeof value !== 'object') return value;
  if (Array.isArray(value.richText)) return value.richText.map(part => part.text || '').join('');
  if ('formula' in value || 'sharedFormula' in value) return unwrapCell(value.result);
  if ('error' in value) return '';
  if ('result' in value) return unwrapCell(value.result);
  if ('text' in value) return String(value.text ?? '');
  return String(value);
}

function cloneStyleValue(value) {
  if (Array.isArray(value)) return value.map(cloneStyleValue);
  if (value && typeof value === 'object') {
    const out = {};
    for (const [k, v] of Object.entries(value)) out[k] = cloneStyleValue(v);
    return out;
  }
  return value;
}

function applyCellStyle(cell, style) {
  if (!style) return;
  for (const [key, value] of Object.entries(style)) {
    if (value === undefined) continue;
    cell[key] = cloneStyleValue(value);
  }
}

// ---------- Styles -----------------------------------------------------------
const THIN = { style: 'thin', color: { argb: 'FFE2E8F0' } };
const BOX_BORDER = { top: THIN, left: THIN, bottom: THIN, right: THIN };
const TITLE_STYLE = {
  font: { name: 'Calibri', size: 18, bold: true, color: { argb: 'FFFFFFFF' } },
  fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4F46E5' } },
  alignment: { vertical: 'middle', horizontal: 'left', indent: 1 }
};
const SUBTITLE_STYLE = {
  font: { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF64748B' } },
  fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2FF' } },
  alignment: { vertical: 'middle', horizontal: 'left', indent: 1 }
};
const NOTE_STYLE = {
  font: { name: 'Calibri', size: 9, color: { argb: 'FF64748B' } },
  alignment: { vertical: 'middle', horizontal: 'left', indent: 1 }
};
const KPI_LABEL_STYLE = {
  font: { name: 'Calibri', size: 9, bold: true, color: { argb: 'FF4338CA' } },
  fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2FF' } },
  alignment: { vertical: 'middle', horizontal: 'left', indent: 1 },
  border: BOX_BORDER
};
const kpiValueStyle = (color, percent) => ({
  font: { name: 'Calibri', size: 15, bold: true, color: { argb: color || 'FF0F172A' } },
  fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } },
  alignment: { vertical: 'middle', horizontal: 'left', indent: 1 },
  border: BOX_BORDER,
  numFmt: percent ? '0.0%' : '#,##0.00'
});
const TABLE_TITLE_STYLE = {
  font: { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } },
  fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } },
  alignment: { vertical: 'middle', horizontal: 'left', indent: 1 }
};
const TABLE_HEAD_STYLE = (alignRight) => ({
  font: { name: 'Calibri', size: 9, bold: true, color: { argb: 'FF334155' } },
  fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } },
  alignment: { vertical: 'middle', horizontal: alignRight ? 'right' : 'left', indent: 1 },
  border: BOX_BORDER
});
const tableBodyStyle = (alignRight, isTotal) => ({
  font: { name: 'Calibri', size: 10, bold: !!isTotal, color: { argb: isTotal ? 'FF0F172A' : 'FF334155' } },
  fill: isTotal ? { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2FF' } } : undefined,
  alignment: { vertical: 'middle', horizontal: alignRight ? 'right' : 'left', indent: alignRight ? 1 : 1 },
  border: BOX_BORDER,
  numFmt: alignRight ? '#,##0.00' : undefined
});

const HEADER_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } };
const HEADER_FONT = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };

// ---------- Generic grid sheet (ledgers, logs) --------------------------------
function addGridSheet(wb, { name, columns, rows, tabColor }) {
  const ws = wb.addWorksheet(name, {
    views: [{ state: 'frozen', ySplit: 1 }],
    properties: { tabColor: { argb: tabColor } }
  });
  ws.columns = columns.map(col => ({ header: col.header, width: col.width }));
  const headerRow = ws.getRow(1);
  headerRow.height = 24;
  columns.forEach((col, i) => {
    const cell = headerRow.getCell(i + 1);
    cell.font = cloneStyleValue(HEADER_FONT);
    cell.fill = cloneStyleValue(HEADER_FILL);
    cell.alignment = { vertical: 'middle', horizontal: 'left' };
    cell.border = { bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } } };
    if (col.hidden) ws.getColumn(i + 1).hidden = true;
  });

  for (const entry of rows) {
    const row = ws.addRow(columns.map(col => cellOutValue(col, entry)));
    columns.forEach((col, i) => {
      const cell = row.getCell(i + 1);
      cell.font = { name: 'Calibri', size: 10, color: { argb: col.hidden ? 'FF64748B' : 'FF0F172A' } };
      const wrap = ['notes', 'description', 'details', 'item', 'asset'].includes(col.field) || col.width >= 30;
      cell.alignment = { vertical: 'top', wrapText: wrap, horizontal: isRightAlignedType(col.type) ? 'right' : 'left' };
      if (col.type === 'money') cell.numFmt = '#,##0.00';
      else if (col.type === 'rate') cell.numFmt = '0.00';
      else if (col.type === 'minutes') cell.numFmt = '0.00';
      else if (col.type === 'tenure') cell.numFmt = '0';
      else if (col.type === 'id' && sheetsWithTextId.has(name)) cell.numFmt = '@';
    });
  }

  const lastRow = Math.max(1, rows.length + 1);
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: lastRow, column: columns.length } };
  return ws;
}

// Sheets whose ID column is a native text lookup key should never be coerced to numbers.
const sheetsWithTextId = new Set(['Loans', 'Liabilities', 'Liability Payments']);

function isRightAlignedType(type) {
  return ['money', 'rate', 'minutes', 'tenure'].includes(type);
}

function cellOutValue(col, entry) {
  const value = entry ? entry[col.field] : '';
  switch (col.type) {
    case 'money':
    case 'rate':
    case 'minutes':
    case 'tenure':
      return Number.isFinite(Number(value)) ? Number(value) : 0;
    case 'date':
      return value ? toDateOnly(value) : '';
    case 'month':
      return normalizeMonthValue(value);
    case 'fy':
      return normalizeFY(value);
    case 'timestamp':
      return value ? toIsoTimestamp(value) : '';
    case 'id':
      return String(value ?? '');
    default:
      return value == null ? '' : String(value);
  }
}

// ---------- Dashboard ---------------------------------------------------------
function excelFormula(formula, result) {
  const expr = typeof formula === 'string' && formula.startsWith('=') ? formula.slice(1) : String(formula || '');
  const obj = { formula: expr };
  if (result !== undefined && result !== null && Number.isFinite(Number(result))) {
    obj.result = Number(result);
  }
  return obj;
}

function normalizeCellValue(val) {
  if (typeof val === 'string' && val.startsWith('=')) return excelFormula(val);
  return val;
}

function mergeSet(ws, c1, r1, c2, r2, value, style) {
  if (c1 !== c2 || r1 !== r2) ws.mergeCells(r1, c1, r2, c2);
  const first = ws.getCell(r1, c1);
  if (value !== undefined) first.value = normalizeCellValue(value);
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      if (style) applyCellStyle(ws.getCell(r, c), style);
    }
  }
  return first;
}

function addKpi(ws, startCol, labelRow, label, formula, { color, percent = false, result } = {}) {
  const endCol = startCol + 1;
  mergeSet(ws, startCol, labelRow, endCol, labelRow, label, KPI_LABEL_STYLE);
  const value = typeof formula === 'string' && formula.startsWith('=')
    ? excelFormula(formula, result)
    : formula;
  mergeSet(ws, startCol, labelRow + 1, endCol, labelRow + 1, value, kpiValueStyle(color, percent));
  ws.getRow(labelRow).height = 18;
  ws.getRow(labelRow + 1).height = 24;
}

// Writes a table block. Returns the last row used.
function writeTable(ws, { topRow, startCol, endCol, title, headers, rows, numericCols = [], totalLabel = 'Total', totalOverrides = null }) {
  mergeSet(ws, startCol, topRow, endCol, topRow, title, TABLE_TITLE_STYLE);
  ws.getRow(topRow).height = 20;
  const headerRow = topRow + 1;
  const span = endCol - startCol + 1;
  for (let i = 0; i < span; i++) {
    const cell = ws.getCell(headerRow, startCol + i);
    cell.value = headers[i] ?? '';
    applyCellStyle(cell, TABLE_HEAD_STYLE(numericCols.includes(i)));
  }
  const firstDataRow = topRow + 2;
  rows.forEach((rowValues, rIdx) => {
    for (let i = 0; i < span; i++) {
      const cell = ws.getCell(firstDataRow + rIdx, startCol + i);
      cell.value = normalizeCellValue(rowValues[i] ?? '');
      applyCellStyle(cell, tableBodyStyle(numericCols.includes(i), false));
    }
  });
  let lastRow = firstDataRow + rows.length - 1;
  if (totalLabel != null) {
    const totalRow = firstDataRow + rows.length;
    for (let i = 0; i < span; i++) {
      const cell = ws.getCell(totalRow, startCol + i);
      const letter = colLetter(startCol + i);
      if (i === 0) cell.value = totalLabel;
      else if (numericCols.includes(i)) {
        if (totalOverrides && totalOverrides[i] !== undefined) cell.value = normalizeCellValue(totalOverrides[i]);
        else if (rows.length > 0) cell.value = excelFormula(`SUM(${letter}${firstDataRow}:${letter}${totalRow - 1})`);
        else cell.value = 0;
      } else cell.value = '';
      applyCellStyle(cell, tableBodyStyle(numericCols.includes(i), true));
    }
    lastRow = totalRow;
  }
  return lastRow;
}

function buildDashboardSheet(wb, work) {
  const ws = wb.addWorksheet(WORKSHEET_NAMES.dashboard, {
    views: [{ showGridLines: false }],
    properties: { tabColor: { argb: 'FF4F46E5' } }
  });
  ws.columns = [24, 27, 23, 28, 24, 24, 26, 24].map(width => ({ width }));

  mergeSet(ws, 1, 1, 8, 1, 'Dheeraj & Lasya — Wealth Tracker (CorpusIQ)', TITLE_STYLE);
  ws.getRow(1).height = 32;
  mergeSet(ws, 1, 2, 8, 2, 'Live executive summary — every figure below is an Excel formula over the ledger sheets. All app actions are recorded in the Audit Log and Access Log sheets.', SUBTITLE_STYLE);
  ws.getRow(2).height = 20;

  const ov = computeOverview(work);
  const liabPrincipalPaid = round2((work.liabilityPayments || []).reduce((s, p) => s + (Number(p.principal) || 0), 0));
  const liabInterestPaid = round2((work.liabilityPayments || []).reduce((s, p) => s + (Number(p.interest) || 0), 0));
  const loansTakenPrincipal = round2((work.loans || []).reduce((s, l) => s + (loanDirectionLabel(l.direction) === 'Taken' ? (Number(l.principal) || 0) : 0), 0));
  const invPreRef = `'${WORKSHEET_NAMES.preMarriageAssets}'`;
  const invPostRef = `'${WORKSHEET_NAMES.postMarriageAssets}'`;
  const invRealRef = `'${WORKSHEET_NAMES.realEstateAssets}'`;
  const invSumAll = (col) =>
    `SUM(${invPreRef}!${col}2:${col}100000)+SUM(${invPostRef}!${col}2:${col}100000)+SUM(${invRealRef}!${col}2:${col}100000)`;
  const invSumIfAll = (sumCol, criteriaCol, criteriaRef) =>
    `SUMIFS(${invPreRef}!$${sumCol}$2:$${sumCol}$100000,${invPreRef}!$${criteriaCol}$2:$${criteriaCol}$100000,${criteriaRef})` +
    `+SUMIFS(${invPostRef}!$${sumCol}$2:$${sumCol}$100000,${invPostRef}!$${criteriaCol}$2:$${criteriaCol}$100000,${criteriaRef})` +
    `+SUMIFS(${invRealRef}!$${sumCol}$2:$${sumCol}$100000,${invRealRef}!$${criteriaCol}$2:$${criteriaCol}$100000,${criteriaRef})`;

  // Row 4-5: headline KPIs
  addKpi(ws, 1, 4, 'TOTAL INCOME', '=SUM(Income!E2:E100000)', { color: 'FF059669', result: round2(ov.totalIncome) });
  addKpi(ws, 3, 4, 'TOTAL EXPENSES', '=SUM(Expenses!F2:F100000)', { color: 'FFD97706', result: round2(ov.totalExpenses) });
  addKpi(ws, 5, 4, 'TOTAL INVESTED', `=${invSumAll('G')}`, { color: 'FF4F46E5', result: round2(ov.totalInvested) });
  addKpi(ws, 7, 4, 'PORTFOLIO VALUE', `=${invSumAll('H')}`, { color: 'FF0F172A', result: round2(ov.portfolioValue) });

  // Row 7-8: rates
  addKpi(ws, 1, 7, 'NET CASHFLOW', '=A5-C5', { color: 'FF0F172A', result: round2(ov.netCashflow) });
  addKpi(ws, 3, 7, 'SAVINGS RATE', '=IFERROR(A8/A5,0)', { color: 'FF059669', percent: true, result: ov.totalIncome > 0 ? ov.netCashflow / ov.totalIncome : 0 });
  addKpi(ws, 5, 7, 'INVESTMENT RATE (POST-MARRIAGE)', `=IFERROR(SUM(${invPostRef}!G2:G100000)/A5,0)`, { color: 'FF4F46E5', percent: true, result: ov.totalIncome > 0 ? ov.postInvested / ov.totalIncome : 0 });
  addKpi(ws, 7, 7, 'PORTFOLIO GAIN / LOSS', '=G5-E5', { color: 'FF059669', result: round2(ov.gain) });

  // Row 10-11: liabilities & loans
  addKpi(ws, 1, 10, 'LIABILITIES OUTSTANDING', '=SUM(Liabilities!F2:F100000)', { color: 'FFE11D48', result: ov.liabilitiesOutstanding });
  addKpi(ws, 3, 10, 'LIABILITY PRINCIPAL PAID', "=SUM('Liability Payments'!E2:E100000)", { color: 'FF4F46E5', result: liabPrincipalPaid });
  addKpi(ws, 5, 10, 'LIABILITY INTEREST PAID', "=SUM('Liability Payments'!F2:F100000)", { color: 'FFD97706', result: liabInterestPaid });
  addKpi(ws, 7, 10, 'LOANS TAKEN — PRINCIPAL', '=SUMIFS(Loans!F2:F100000,Loans!C2:C100000,"Taken")', { color: 'FFE11D48', result: loansTakenPrincipal });

  mergeSet(ws, 1, 12, 8, 12, 'Tip: keep the hidden ID columns (Entry ID / Event ID) intact — the tracker uses them to match rows for deletes, merges and idempotent replays.', NOTE_STYLE);

  const lists = { ...DEFAULT_LISTS, ...(work.lists || {}) };

  // ----- Section 1 (row 14): Income by Owner | Income by Source | Expenses by Tier | Investments by Phase
  const top1 = 14;
  const ownerRows = lists.owners.map((owner, i) => [
    owner, `=SUMIFS(Income!$E$2:$E$100000,Income!$B$2:$B$100000,$A${top1 + 2 + i})`
  ]);
  const nextOwner = writeTable(ws, {
    topRow: top1, startCol: 1, endCol: 2, title: 'Income by Owner', headers: ['Owner', 'Amount (INR)'],
    rows: ownerRows, numericCols: [1]
  });

  const sourceRows = lists.incomeSources.map((source, i) => [
    source, `=SUMIFS(Income!$E$2:$E$100000,Income!$C$2:$C$100000,$C${top1 + 2 + i})`
  ]);
  const nextSource = writeTable(ws, {
    topRow: top1, startCol: 3, endCol: 4, title: 'Income by Source', headers: ['Source', 'Amount (INR)'],
    rows: sourceRows, numericCols: [1]
  });

  const tierRows = lists.expenseTiers.map((tier, i) => [
    tier, `=SUMIFS(Expenses!$F$2:$F$100000,Expenses!$B$2:$B$100000,$E${top1 + 2 + i})`
  ]);
  const nextTier = writeTable(ws, {
    topRow: top1, startCol: 5, endCol: 6, title: 'Expenses by Tier', headers: ['Tier', 'Amount (INR)'],
    rows: tierRows, numericCols: [1]
  });

  const phaseRows = [
    ['Pre-Marriage', `=SUM(${invPreRef}!$G$2:$G$100000)`],
    ['Post-Marriage', `=SUM(${invPostRef}!$G$2:$G$100000)`],
    ['Real Estate', `=SUM(${invRealRef}!$G$2:$G$100000)`]
  ];
  const nextPhase = writeTable(ws, {
    topRow: top1, startCol: 7, endCol: 8, title: 'Investments by Phase (Invested)', headers: ['Phase', 'Invested (INR)'],
    rows: phaseRows, numericCols: [1]
  });

  // ----- Section 2: Investments by Category (A:D) | Expenses by Category (E:F) | Portfolio by Owner (G:H)
  const top2 = Math.max(nextOwner, nextSource, nextTier, nextPhase) + 2;
  const catRows = lists.corpusCategories.map((cat, i) => {
    const row = top2 + 2 + i;
    return [
      cat,
      `=${invSumIfAll('G', 'E', `$A${row}`)}`,
      `=${invSumIfAll('H', 'E', `$A${row}`)}`,
      `=C${row}-B${row}`
    ];
  });
  const nextCat = writeTable(ws, {
    topRow: top2, startCol: 1, endCol: 4,
    title: 'Investments by CorpusIQ Category',
    headers: ['CorpusIQ Category', 'Invested (INR)', 'Current Value (INR)', 'Gain / Loss (INR)'],
    rows: catRows, numericCols: [1, 2, 3]
  });

  const expCatRows = lists.expenseCategories.map((cat, i) => {
    const row = top2 + 2 + i;
    return [cat, `=SUMIFS(Expenses!$F$2:$F$100000,Expenses!$C$2:$C$100000,$E${row})`];
  });
  const nextExpCat = writeTable(ws, {
    topRow: top2, startCol: 5, endCol: 6, title: 'Expenses by Category',
    headers: ['Category', 'Amount (INR)'], rows: expCatRows, numericCols: [1]
  });

  const invOwnerRows = lists.owners.map((owner, i) => {
    const row = top2 + 2 + i;
    return [owner, `=${invSumIfAll('H', 'D', `$G${row}`)}`];
  });
  const nextInvOwner = writeTable(ws, {
    topRow: top2, startCol: 7, endCol: 8, title: 'Portfolio Value by Owner',
    headers: ['Owner', 'Current Value (INR)'], rows: invOwnerRows, numericCols: [1]
  });

  // ----- Section 3: Liabilities (A:F) | Loan payments summary (G:H)
  const top3 = Math.max(nextCat, nextExpCat, nextInvOwner) + 2;
  const liabilities = work.liabilities || [];
  const liabRows = liabilities.map((lia, i) => {
    const row = top3 + 2 + i;
    return [
      lia.id, lia.name,
      `=SUMIFS(Liabilities!$F$2:$F$100000,Liabilities!$A$2:$A$100000,$A${row})`,
      `=SUMIFS('Liability Payments'!$E$2:$E$100000,'Liability Payments'!$B$2:$B$100000,$A${row})`,
      `=SUMIFS('Liability Payments'!$F$2:$F$100000,'Liability Payments'!$B$2:$B$100000,$A${row})`,
      `=D${row}+E${row}`
    ];
  });
  const nextLiab = writeTable(ws, {
    topRow: top3, startCol: 1, endCol: 6, title: 'Liabilities & FY Repayments',
    headers: ['Liability ID', 'Liability Name', 'Outstanding (INR)', 'Principal Paid', 'Interest Paid', 'Total Repaid'],
    rows: liabRows.length ? liabRows : [['—', 'No liabilities recorded', 0, 0, 0, 0]],
    numericCols: [2, 3, 4, 5], totalLabel: liabRows.length ? 'Total' : null
  });

  const loanSummaryRows = [
    ['Total loan payments', "=SUM('Loan Payments'!$D$2:$D$100000)"],
    ['Principal portion paid', "=SUM('Loan Payments'!$E$2:$E$100000)"],
    ['Interest portion paid', "=SUM('Loan Payments'!$F$2:$F$100000)"],
    ['Loans taken — principal', '=SUMIFS(Loans!$F$2:$F$100000,Loans!$C$2:$C$100000,"Taken")'],
    ['Loans given — principal', '=SUMIFS(Loans!$F$2:$F$100000,Loans!$C$2:$C$100000,"Given")']
  ];
  const nextLoans = writeTable(ws, {
    topRow: top3, startCol: 7, endCol: 8, title: 'Loan Payments Summary',
    headers: ['Metric', 'Amount (INR)'], rows: loanSummaryRows, numericCols: [1], totalLabel: null
  });

  const footerRow = Math.max(nextLiab, nextLoans) + 2;
  mergeSet(ws, 1, footerRow, 8, footerRow,
    `Generated by Wealth Tracker v${APP_VERSION} • Ledger sheets: Income, Expenses, Marriage Expenses, Pre-Marriage Assets, Post-Marriage Assets, Real Estate Assets, Loans, Loan Payments, Liabilities, Liability Payments, Future Plans, Wealth 2050. Do not rename sheets or header rows — the app reads them by name.`,
    NOTE_STYLE);
  return ws;
}

// ---------- Categories & Lists ------------------------------------------------
function buildCategoriesSheet(wb, work) {
  const columns = LIST_META.map(meta => ({ key: meta.key, title: meta.title }));
  const ws = wb.addWorksheet(WORKSHEET_NAMES.categories, {
    views: [{ state: 'frozen', ySplit: 1 }],
    properties: { tabColor: { argb: 'FF0EA5E9' } }
  });
  ws.columns = columns.map(() => ({ width: 30 }));
  columns.forEach((col, i) => {
    const cell = ws.getCell(1, i + 1);
    cell.value = col.title;
    cell.font = cloneStyleValue(HEADER_FONT);
    cell.fill = cloneStyleValue(HEADER_FILL);
    cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
  });
  ws.getRow(1).height = 30;
  const lists = work.lists || {};
  let maxLen = 1;
  columns.forEach(col => { maxLen = Math.max(maxLen, (lists[col.key] || []).length); });
  for (let r = 0; r < maxLen; r++) {
    columns.forEach((col, i) => {
      const cell = ws.getCell(r + 2, i + 1);
      cell.value = (lists[col.key] || [])[r] ?? '';
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      cell.alignment = { vertical: 'top', horizontal: 'left', wrapText: true };
    });
  }
  return ws;
}

// ---------- Log sheets -------------------------------------------------------
function buildAccessLogSheet(wb, work) {
  const rows = Array.isArray(work.accessLog) ? work.accessLog : [];
  const ws = addGridSheet(wb, {
    name: WORKSHEET_NAMES.accessLog, columns: ACCESS_LOG_COLUMNS, rows, tabColor: 'FF0D9488'
  });
  // Highlight Active rows in green, Ended rows in muted grey.
  rows.forEach((row, rIdx) => {
    const statusCell = ws.getRow(rIdx + 2).getCell(8);
    const active = String(row.status || '').toLowerCase() === 'active';
    statusCell.font = { name: 'Calibri', size: 10, bold: active, color: { argb: active ? 'FF047857' : 'FF64748B' } };
  });
  return ws;
}

function buildAuditLogSheet(wb, work) {
  const rows = Array.isArray(work.auditLog) ? work.auditLog : [];
  const ws = addGridSheet(wb, {
    name: WORKSHEET_NAMES.auditLog, columns: AUDIT_LOG_COLUMNS, rows, tabColor: 'FFF59E0B'
  });
  return ws;
}

// ---------- Public builder -----------------------------------------------------
/**
 * Builds a complete ExcelJS workbook from a work object.
 * Rows with missing IDs are tolerated: ledger IDs are read straight from the data.
 */
export function buildWorkbook(ExcelJS, work, { generatedAt = new Date().toISOString() } = {}) {
  if (!ExcelJS || typeof ExcelJS.Workbook !== 'function') {
    throw new Error('ExcelJS is required to build the workbook.');
  }
  const wb = new ExcelJS.Workbook();
  try { wb.creator = 'Dheeraj & Lasya Wealth Tracker'; } catch { /* ignore */ }
  wb.lastModifiedBy = 'Wealth Tracker';
  wb.created = new Date(generatedAt);
  wb.modified = new Date(generatedAt);
  wb.title = 'Dheeraj & Lasya — Wealth Tracker (CorpusIQ)';
  wb.subject = 'GitHub-backed personal wealth tracker workbook';
  wb.calcProperties.fullCalcOnLoad = true;

  const safeWork = work || {};
  buildDashboardSheet(wb, safeWork);
  for (const spec of LEDGER_SHEET_SPECS) {
    let rows = Array.isArray(safeWork[spec.ledger]) ? safeWork[spec.ledger] : [];
    if (spec.ledger === 'investments' && spec.sheetPhase) {
      rows = rows.filter(r => investmentPhase(r) === spec.sheetPhase);
    }
    addGridSheet(wb, { name: spec.sheetName, columns: spec.columns, rows, tabColor: spec.tabColor });
  }
  buildCategoriesSheet(wb, safeWork);
  buildAccessLogSheet(wb, safeWork);
  buildAuditLogSheet(wb, safeWork);
  return wb;
}

export async function buildWorkbookBuffer(ExcelJS, work, options = {}) {
  const { encrypted = true, ...buildOptions } = options || {};
  const wb = buildWorkbook(ExcelJS, work, buildOptions);
  if (encrypted) await encryptWorkbookCells(wb);
  return wb.xlsx.writeBuffer();
}

// ---------- Parser ---------------------------------------------------------------
function findWorksheet(wb, name) {
  const exact = wb.worksheets.find(ws => ws.name === name);
  if (exact) return exact;
  const target = name.trim().toLowerCase();
  return wb.worksheets.find(ws => ws.name.trim().toLowerCase() === target) || null;
}

function readMatrix(ws) {
  const matrix = [];
  const rowCount = ws.rowCount || 0;
  const colCount = ws.columnCount || 0;
  for (let r = 1; r <= rowCount; r++) {
    const row = ws.getRow(r);
    const arr = new Array(colCount + 1).fill('');
    for (let c = 1; c <= colCount; c++) arr[c] = unwrapCell(row.getCell(c).value);
    matrix[r] = arr;
  }
  return matrix;
}

function findHeaderRow(matrix, aliasMap, minScore = 2, maxScan = 40) {
  let bestRow = -1;
  let bestScore = 0;
  const last = Math.min(matrix.length - 1, maxScan);
  for (let r = 1; r <= last; r++) {
    const row = matrix[r] || [];
    let score = 0;
    for (let c = 1; c < row.length; c++) {
      const canon = normalizeHeader(row[c]);
      if (canon && Object.prototype.hasOwnProperty.call(aliasMap, canon)) score++;
    }
    if (score > bestScore && score >= minScore) {
      bestScore = score;
      bestRow = r;
    }
  }
  return bestRow;
}

function deterministicLegacyId(ledger, entry) {
  const cfg = LEDGER_CONFIG[ledger];
  const parts = [cfg.sheetName];
  for (const field of cfg.fields) {
    if (field === 'id') continue;
    parts.push(entry[field] ?? '');
  }
  return `${cfg.idPrefix}_legacy_${hashString(JSON.stringify(parts))}`;
}

function parseLedgerSheet(ws, spec) {
  const matrix = readMatrix(ws);
  if (!matrix.length) return [];
  const aliases = LEDGER_ALIASES[spec.ledger];
  const cfg = LEDGER_CONFIG[spec.ledger];
  const headerRow = findHeaderRow(matrix, aliases, 2);
  if (headerRow < 0) return [];
  const headerCells = matrix[headerRow] || [];
  const colMap = {};
  for (let c = 1; c < headerCells.length; c++) {
    const canon = normalizeHeader(headerCells[c]);
    const field = aliases[canon];
    if (field && colMap[field] === undefined) colMap[field] = c;
  }
  const seenIds = new Set();
  const entries = [];
  for (let r = headerRow + 1; r < matrix.length; r++) {
    const row = matrix[r] || [];
    const raw = {};
    let anyValue = false;
    for (const [field, c] of Object.entries(colMap)) {
      const v = row[c];
      raw[field] = v;
      if (v !== '' && v != null) anyValue = true;
    }
    if (!anyValue) continue;
    const stampBy = String(raw.updatedBy ?? '').trim();
    const stampAt = toIsoTimestamp(raw.updatedAt);
    delete raw.updatedBy;
    delete raw.updatedAt;
    if (raw.id !== undefined) raw.id = String(raw.id ?? '').trim();
    // Ignore rows that only contain an ID or audit stamp (no business data at all).
    const hasBusiness = Object.entries(raw).some(([field, v]) => field !== 'id' && v !== '' && v != null);
    if (!hasBusiness) continue;

    const entry = normalizeParserEntry(spec.ledger, raw);
    if (!entry.id || seenIds.has(entry.id)) {
      const base = deterministicLegacyId(spec.ledger, entry);
      let id = base;
      let n = 2;
      while (seenIds.has(id)) id = `${base}_${n++}`;
      entry.id = id;
    }
    seenIds.add(entry.id);
    entry.updatedBy = stampBy;
    entry.updatedAt = stampAt;
    entries.push(entry);
  }
  return entries;
}

// Convert raw cell values (Date objects, Excel serials, etc.) using the same
// normalisation rules as the app, without importing normalizeEntry's strict id logic.
function normalizeParserEntry(ledger, raw) {
  const cfg = LEDGER_CONFIG[ledger];
  const out = { id: String(raw.id ?? '').trim() };
  for (const field of cfg.fields) {
    if (field === 'id') continue;
    const value = raw[field];
    if (value === undefined || value === null) {
      out[field] = cfg.numbers.includes(field) ? 0 : '';
      continue;
    }
    if (cfg.numbers.includes(field)) {
      let n = 0;
      if (typeof value === 'number') n = Number.isFinite(value) ? value : 0;
      else {
        const cleaned = String(value).replace(/[₹,\s]/g, '').replace(/^\((.*)\)$/, '-$1');
        const parsed = Number(cleaned);
        n = Number.isFinite(parsed) ? parsed : 0;
      }
      if (cfg.money.includes(field)) n = round2(n);
      if (field === 'tenure') n = Math.max(0, Math.round(n));
      if (field === 'rate') n = Math.max(0, n);
      out[field] = n;
    } else if (cfg.dates.includes(field)) {
      out[field] = toDateOnly(value);
    } else if (field === 'asOf') {
      out[field] = normalizeMonthValue(value);
    } else if (field === 'fy') {
      out[field] = normalizeFY(typeof value === 'string' ? value : String(value ?? ''));
    } else if (field === 'phase') {
      const text = String(value ?? '').trim();
      if (/^pre/i.test(text)) out[field] = 'Pre-Marriage';
      else if (/^post/i.test(text)) out[field] = 'Post-Marriage';
      else if (/^real/i.test(text)) out[field] = 'Real Estate';
      else out[field] = '';
    } else if (field === 'direction') {
      out[field] = String(value ?? '').trim().toLowerCase() === 'given' ? 'Given' : 'Taken';
    } else {
      out[field] = String(value ?? '').trim();
    }
  }
  if (ledger === 'investments') {
    if (!out.phase) {
      if (String(out.category || '').trim().toLowerCase() === 'real estate') out.phase = 'Real Estate';
      else if (String(out.type || '').trim() === 'Existing Holding' || /pre[-\s]?marriage/i.test(String(out.notes || ''))) out.phase = 'Pre-Marriage';
      else out.phase = 'Post-Marriage';
    }
  }
  if (ledger === 'liabilities' && !out.type) out.type = 'Debt';
  return out;
}

function parseAccessLogSheet(ws) {
  const matrix = readMatrix(ws);
  const headerRow = findHeaderRow(matrix, ACCESS_ALIASES, 3);
  if (headerRow < 0) return [];
  const headerCells = matrix[headerRow] || [];
  const colMap = {};
  for (let c = 1; c < headerCells.length; c++) {
    const field = ACCESS_ALIASES[normalizeHeader(headerCells[c])];
    if (field && colMap[field] === undefined) colMap[field] = c;
  }
  const out = [];
  for (let r = headerRow + 1; r < matrix.length; r++) {
    const row = matrix[r] || [];
    const raw = {};
    let any = false;
    for (const [field, c] of Object.entries(colMap)) {
      const v = row[c];
      raw[field] = v;
      if (v !== '' && v != null) any = true;
    }
    if (!any) continue;
    const minutesRaw = raw.timeSpentMinutes;
    const minutes = typeof minutesRaw === 'number' ? minutesRaw : Number(String(minutesRaw ?? '').replace(/[,\s]/g, '')) || 0;
    const statusRaw = String(raw.status ?? '').trim();
    out.push({
      sessionId: String(raw.sessionId ?? '').trim(),
      user: String(raw.user ?? '').trim(),
      email: String(raw.email ?? '').trim(),
      loginAt: toIsoTimestamp(raw.loginAt),
      lastSeenAt: toIsoTimestamp(raw.lastSeenAt),
      timeSpent: String(raw.timeSpent ?? '0s').trim() || '0s',
      timeSpentMinutes: Math.max(0, minutes),
      status: statusRaw.toLowerCase() === 'active' ? 'Active' : (statusRaw || 'Ended')
    });
  }
  return out;
}

function parseAuditLogSheet(ws) {
  const matrix = readMatrix(ws);
  const headerRow = findHeaderRow(matrix, AUDIT_ALIASES, 3);
  if (headerRow < 0) return [];
  const headerCells = matrix[headerRow] || [];
  const colMap = {};
  for (let c = 1; c < headerCells.length; c++) {
    const field = AUDIT_ALIASES[normalizeHeader(headerCells[c])];
    if (field && colMap[field] === undefined) colMap[field] = c;
  }
  const out = [];
  const seenEventIds = new Set();
  for (let r = headerRow + 1; r < matrix.length; r++) {
    const row = matrix[r] || [];
    const raw = {};
    let any = false;
    for (const [field, c] of Object.entries(colMap)) {
      const v = row[c];
      raw[field] = v;
      if (v !== '' && v != null) any = true;
    }
    if (!any) continue;
    const event = {
      eventId: String(raw.eventId ?? '').trim(),
      timestamp: toIsoTimestamp(raw.timestamp),
      user: String(raw.user ?? '').trim(),
      email: String(raw.email ?? '').trim(),
      action: String(raw.action ?? '').trim(),
      ledger: String(raw.ledger ?? '').trim(),
      entryId: String(raw.entryId ?? '').trim(),
      description: String(raw.description ?? '').trim(),
      details: String(raw.details ?? '').trim()
    };
    if (!event.eventId || seenEventIds.has(event.eventId)) {
      const base = `evt_legacy_${hashString(JSON.stringify([event.timestamp, event.user, event.action, event.ledger, event.entryId, event.description]))}`;
      let id = base;
      let n = 2;
      while (seenEventIds.has(id)) id = `${base}_${n++}`;
      event.eventId = id;
    }
    seenEventIds.add(event.eventId);
    out.push(event);
  }
  return out;
}

function parseCategoriesSheet(ws) {
  const matrix = readMatrix(ws);
  const headerRow = findHeaderRow(matrix, CATEGORY_ALIASES, 1, 30);
  if (headerRow < 0) return {};
  const headerCells = matrix[headerRow] || [];
  const mapped = [];
  for (let c = 1; c < headerCells.length; c++) {
    const key = CATEGORY_ALIASES[normalizeHeader(headerCells[c])];
    if (key && !mapped.some(m => m.key === key)) mapped.push({ key, c });
  }
  const lists = {};
  for (const { key, c } of mapped) {
    const seen = new Set();
    const items = [];
    for (let r = headerRow + 1; r < matrix.length; r++) {
      const v = matrix[r] ? matrix[r][c] : '';
      const text = v == null ? '' : String(v).trim();
      if (text && !seen.has(text)) { seen.add(text); items.push(text); }
    }
    if (items.length) lists[key] = items;
  }
  return lists;
}

/**
 * Parses an .xlsx workbook (ArrayBuffer / Uint8Array / Buffer) and returns the
 * recognised sheet data. Only sheets that exist are present in the result.
 */
export async function parseWorkbook(ExcelJS, input) {
  if (!ExcelJS || typeof ExcelJS.Workbook !== 'function') {
    throw new Error('ExcelJS is required to parse the workbook.');
  }
  const wb = new ExcelJS.Workbook();
  try {
    await wb.xlsx.load(input);
  } catch (err) {
    throw new InvalidWorkbookError(`Could not read the Excel file — it may be corrupted or not a valid .xlsx workbook. (${(err && err.message) || 'parse error'})`);
  }
  if (!wb.worksheets || !wb.worksheets.length) {
    throw new InvalidWorkbookError('The workbook has no worksheets.');
  }
  await decryptWorkbookCells(wb);

  const presentSheets = [];
  const ledgers = {};
  const headerRows = {};
  for (const spec of LEDGER_SHEET_SPECS) {
    const ws = findWorksheet(wb, spec.sheetName);
    if (!ws) continue;
    presentSheets.push(spec.sheetName);
    const entries = parseLedgerSheet(ws, spec);
    if (spec.ledger === 'investments' && spec.sheetPhase) {
      // The worksheet tab is the authoritative phase bucket for the two-tab layout.
      entries.forEach(entry => { entry.phase = spec.sheetPhase; });
    }
    if (Array.isArray(ledgers[spec.ledger])) ledgers[spec.ledger].push(...entries);
    else ledgers[spec.ledger] = entries;
  }

  // Backward compatibility: older workbooks stored every asset in one
  // "Investments" tab. Use it only when the new split tabs are absent.
  const hasSplitInvestmentSheets =
    presentSheets.includes(WORKSHEET_NAMES.preMarriageAssets) ||
    presentSheets.includes(WORKSHEET_NAMES.postMarriageAssets) ||
    presentSheets.includes(WORKSHEET_NAMES.realEstateAssets);
  if (!hasSplitInvestmentSheets) {
    const legacyWs = findWorksheet(wb, WORKSHEET_NAMES.investments);
    if (legacyWs) {
      presentSheets.push(WORKSHEET_NAMES.investments);
      ledgers.investments = parseLedgerSheet(legacyWs, LEGACY_INVESTMENT_SHEET_SPEC);
    }
  }

  let lists = {};
  const catWs = findWorksheet(wb, WORKSHEET_NAMES.categories);
  if (catWs) {
    presentSheets.push(WORKSHEET_NAMES.categories);
    lists = parseCategoriesSheet(catWs);
  }

  let accessLog;
  const accessWs = findWorksheet(wb, WORKSHEET_NAMES.accessLog);
  if (accessWs) {
    presentSheets.push(WORKSHEET_NAMES.accessLog);
    accessLog = parseAccessLogSheet(accessWs);
  }

  let auditLog;
  const auditWs = findWorksheet(wb, WORKSHEET_NAMES.auditLog);
  if (auditWs) {
    presentSheets.push(WORKSHEET_NAMES.auditLog);
    auditLog = parseAuditLogSheet(auditWs);
  }

  if (!presentSheets.length) {
    throw new InvalidWorkbookError('This file does not look like a Wealth Tracker workbook — none of the expected sheets (Income, Expenses, Marriage Expenses, Pre-Marriage Assets, Post-Marriage Assets, Real Estate Assets, Loans, Loan Payments, Liabilities, Liability Payments, Future Plans, Categories & Lists, Access Log, Audit Log) were found.');
  }

  const result = { ledgers, lists, presentSheets, headerRows };
  if (accessLog !== undefined) result.accessLog = accessLog;
  if (auditLog !== undefined) result.auditLog = auditLog;
  return result;
}

export { LIST_KEYS };
