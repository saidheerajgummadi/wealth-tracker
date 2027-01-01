// ---------------------------------------------------------------------------
// Pure formatting, date, domain and calculation helpers.
// No DOM access here so the same code powers the app, workbook builder & tests.
// ---------------------------------------------------------------------------

export const MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
export const STOCK_PORTFOLIO_CATEGORY = 'Indian Equities';
// CorpusIQ categories rendered as expandable portfolio groups in the
// Investments tab (shown as "<Phase> – <label>").
export const PORTFOLIO_CATEGORY_LABELS = {
  'Indian Equities': 'Stocks',
  'Mutual Funds': 'Mutual Funds'
};

// ---------- Numbers & currency ----------------------------------------------
export const round2 = (n) => Math.round((Number(n) || 0) * 100) / 100;

export function formatINR(num) {
  const n = Number(num) || 0;
  return (n < 0 ? '-₹' : '₹') + Math.abs(n).toLocaleString('en-IN', { maximumFractionDigits: 0 });
}

export function formatINR2(num) {
  const n = Number(num) || 0;
  return (n < 0 ? '-₹' : '₹') + Math.abs(n).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

// Compact crore display for FIRE-scale numbers, e.g. ₹5.92 Cr / ₹48.3 L.
export function formatINRCr(num) {
  const n = Math.abs(Number(num) || 0);
  const sign = (Number(num) || 0) < 0 ? '-' : '';
  if (n >= 1e7) return `${sign}₹${(n / 1e7).toLocaleString('en-IN', { maximumFractionDigits: 2 })} Cr`;
  if (n >= 1e5) return `${sign}₹${(n / 1e5).toLocaleString('en-IN', { maximumFractionDigits: 1 })} L`;
  return formatINR(num);
}

// Ported from the original tracker: up to 2 decimals, no fixed trailing zeros.
export function formatMoney(num) {
  const n = Number(num) || 0;
  return '₹' + n.toLocaleString('en-IN', { maximumFractionDigits: 2 });
}

export function formatNumber(num, digits = 0) {
  const n = Number(num);
  if (!Number.isFinite(n)) return '—';
  return n.toLocaleString('en-IN', { maximumFractionDigits: digits });
}

// ---------- Strings & IDs ---------------------------------------------------
export function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export function makeId(prefix = 'id') {
  let rand = '';
  try {
    if (globalThis.crypto && typeof globalThis.crypto.randomUUID === 'function') {
      rand = globalThis.crypto.randomUUID().replace(/-/g, '').slice(0, 16);
    }
  } catch { /* ignore */ }
  if (!rand) rand = Date.now().toString(36) + Math.random().toString(36).slice(2, 10);
  return `${prefix}_${rand}`;
}

// Deterministic 32-bit FNV-1a hash rendered as base36 (used for stable legacy IDs).
export function hashString(text) {
  let hash = 0x811c9dc5;
  const str = String(text);
  for (let i = 0; i < str.length; i++) {
    hash ^= str.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193);
  }
  return (hash >>> 0).toString(36);
}

// ---------- Local date helpers ---------------------------------------------
export const pad2 = (n) => String(n).padStart(2, '0');

export function localDateStr(d = new Date()) {
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

export function localMonthStr(d = new Date()) {
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}`;
}

export function getMonthKey(dateStr) {
  if (!dateStr) return 'Unknown';
  const iso = toDateOnly(dateStr);
  const m = /^(\d{4})-(\d{2})/.exec(iso);
  if (m) {
    const monthIndex = Number(m[2]) - 1;
    if (monthIndex >= 0 && monthIndex < 12) return `${MONTH_NAMES[monthIndex]} ${m[1]}`;
  }
  const d = new Date(dateStr);
  if (isNaN(d.getTime())) return String(dateStr).slice(0, 7) || 'Unknown';
  return `${MONTH_NAMES[d.getMonth()]} ${d.getFullYear()}`;
}

export function normalizeMonthValue(raw) {
  if (raw == null || raw === '') return '';
  if (raw instanceof Date) {
    return isNaN(raw.getTime()) ? '' : `${raw.getUTCFullYear()}-${pad2(raw.getUTCMonth() + 1)}`;
  }
  if (typeof raw === 'number') {
    const d = excelSerialToDate(raw);
    return d ? `${d.getUTCFullYear()}-${pad2(d.getUTCMonth() + 1)}` : '';
  }
  const s = String(raw).trim();
  if (!s) return '';
  const iso = /^(\d{4})[-/](\d{1,2})/.exec(s);
  if (iso) return `${iso[1]}-${pad2(iso[2])}`;
  return s;
}

export function formatMonthLabel(raw) {
  const s = normalizeMonthValue(raw);
  const m = /^(\d{4})-(\d{2})$/.exec(s);
  if (!m) return s || '—';
  const monthName = MONTH_NAMES[Number(m[2]) - 1];
  return monthName ? `${monthName} ${m[1]}` : s;
}

// Fiscal year helpers (April–March). Accepts 2026-27, 2026-2027, FY 2026/27 ...
export function normalizeFY(raw) {
  const original = String(raw == null ? '' : raw).trim();
  if (!original) return '';
  const compact = original.replace(/^fy\s*/i, '').replace(/\s+/g, '');
  const m = /^(\d{4})[-/](\d{2}|\d{4})$/.exec(compact);
  if (!m) return original;
  return `${m[1]}-${m[2].length === 2 ? m[2] : m[2].slice(-2)}`;
}

export function parseFYInput(raw) {
  const fy = normalizeFY(raw);
  return /^\d{4}-\d{2}$/.test(fy) ? fy : '';
}

export function formatFY(raw) {
  const fy = normalizeFY(raw);
  if (!fy) return '—';
  return /^\d{4}-\d{2}$/.test(fy) ? `FY ${fy}` : fy;
}

export function currentFY(now = new Date()) {
  const y = now.getFullYear();
  const start = now.getMonth() + 1 >= 4 ? y : y - 1;
  return `${start}-${String(start + 1).slice(-2)}`;
}

// Financial year (April–March, "YYYY-YY") containing a YYYY-MM-DD date.
export function fyForDate(dateStr) {
  const m = /^(\d{4})-(\d{2})/.exec(String(dateStr || ''));
  if (!m) return '';
  const y = Number(m[1]);
  const mo = Number(m[2]);
  const start = mo >= 4 ? y : y - 1;
  return `${start}-${String(start + 1).slice(-2)}`;
}

// ---------- Date parsing (Excel serials, Date objects, text) ----------------
export function excelSerialToDate(serial) {
  const n = Number(serial);
  if (!Number.isFinite(n)) return null;
  const utcMillis = Math.round((n - 25569) * 86400 * 1000);
  const d = new Date(utcMillis);
  return isNaN(d.getTime()) ? null : d;
}

// Normalises dates to plain YYYY-MM-DD (no timezone drift).
export function toDateOnly(value) {
  if (value == null || value === '') return '';
  if (value instanceof Date) return isNaN(value.getTime()) ? '' : value.toISOString().slice(0, 10);
  if (typeof value === 'number') {
    const d = excelSerialToDate(value);
    return d ? d.toISOString().slice(0, 10) : '';
  }
  const s = String(value).trim();
  if (!s) return '';
  let m = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/.exec(s);
  if (m) return `${m[1]}-${pad2(m[2])}-${pad2(m[3])}`;
  if (/^\d{5}(\.\d+)?$/.test(s)) {
    const d = excelSerialToDate(Number(s));
    if (d) return d.toISOString().slice(0, 10);
  }
  const months = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  // 05 Oct 2026 / 5-Oct-2026
  m = /^(\d{1,2})[\s-]([A-Za-z]{3,})[\s,-]+(\d{4})$/.exec(s);
  if (m) {
    const mo = months.indexOf(m[2].slice(0, 3).toLowerCase()) + 1;
    if (mo) return `${m[3]}-${pad2(mo)}-${pad2(m[1])}`;
  }
  // Oct 5, 2026 / October 5 2026
  m = /^([A-Za-z]{3,})[\s-]+(\d{1,2}),?[\s-]+(\d{4})$/.exec(s);
  if (m) {
    const mo = months.indexOf(m[1].slice(0, 3).toLowerCase()) + 1;
    if (mo) return `${m[3]}-${pad2(mo)}-${pad2(m[2])}`;
  }
  // 05/10/2026 or 05-10-2026 (day-first, Indian style; swaps if needed)
  m = /^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})$/.exec(s);
  if (m) {
    let day = Number(m[1]);
    let month = Number(m[2]);
    if (month > 12 && day <= 12) { const t = day; day = month; month = t; }
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) return `${m[3]}-${pad2(month)}-${pad2(day)}`;
  }
  const d = new Date(s);
  if (!isNaN(d.getTime())) return d.toISOString().slice(0, 10);
  return s.slice(0, 10);
}

export function toIsoTimestamp(value) {
  if (value == null || value === '') return '';
  if (value instanceof Date) return isNaN(value.getTime()) ? '' : value.toISOString();
  if (typeof value === 'number') {
    const d = excelSerialToDate(value);
    return d ? d.toISOString() : '';
  }
  const s = String(value).trim();
  if (!s) return '';
  const ms = Date.parse(s);
  return isNaN(ms) ? s : new Date(ms).toISOString();
}

// All displayed times are rendered in IST (Asia/Kolkata) regardless of the
// viewer's device timezone; stored values stay ISO-8601 UTC for sorting.
export const IST_TIME_ZONE = 'Asia/Kolkata';

export function formatDateTime(val, { seconds = false } = {}) {
  if (!val) return '—';
  const d = new Date(val);
  if (isNaN(d.getTime())) return String(val);
  const opts = { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit', timeZone: IST_TIME_ZONE };
  if (seconds) opts.second = '2-digit';
  return `${d.toLocaleString('en-IN', opts)} IST`;
}

export function formatUpdatedAt(val) {
  if (!val) return '—';
  const d = new Date(val);
  if (isNaN(d.getTime())) return escapeHtml(String(val));
  return `${d.toLocaleString('en-IN', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit', timeZone: IST_TIME_ZONE })} IST`;
}

// ---------- Duration helpers (Access Log) -----------------------------------
export function formatDuration(seconds) {
  const total = Math.max(0, Math.floor(Number(seconds) || 0));
  const h = Math.floor(total / 3600);
  const m = Math.floor((total % 3600) / 60);
  const s = total % 60;
  if (h > 0) return h + 'h ' + pad2(m) + 'm ' + pad2(s) + 's';
  if (m > 0) return m + 'm ' + pad2(s) + 's';
  return s + 's';
}

export function minutesBetween(startIso, endIso) {
  const start = Date.parse(startIso);
  const end = Date.parse(endIso);
  if (!Number.isFinite(start) || !Number.isFinite(end)) return 0;
  const seconds = Math.max(0, Math.floor((end - start) / 1000));
  return { seconds, minutes: Math.round((seconds / 60) * 100) / 100, timeSpent: formatDuration(seconds) };
}

// ---------- Marriage settlement helpers -------------------------------------
export const isDheeraj = (name) => /^dheeraj$/i.test(String(name || '').trim());
export const isLasya = (name) => /^lasya$/i.test(String(name || '').trim());

export function computeMarriageSettlement(rows = []) {
  const all = Array.isArray(rows) ? rows : [];
  const totalAll = all.reduce((s, r) => s + (Number(r.amount) || 0), 0);
  const shareDAll = all.reduce((s, r) => s + (Number(r.dheerajShare) || 0), 0);
  const shareLAll = all.reduce((s, r) => s + (Number(r.lasyaShare) || 0), 0);
  const paidDAll = all.reduce((s, r) => s + (isDheeraj(r.paidBy) ? (Number(r.amount) || 0) : 0), 0);
  const paidLAll = all.reduce((s, r) => s + (isLasya(r.paidBy) ? (Number(r.amount) || 0) : 0), 0);
  let lasyaOwesDheeraj = 0;
  let dheerajOwesLasya = 0;
  all.forEach(r => {
    const dShare = Number(r.dheerajShare) || 0;
    const lShare = Number(r.lasyaShare) || 0;
    if (isDheeraj(r.paidBy)) lasyaOwesDheeraj += lShare;
    else if (isLasya(r.paidBy)) dheerajOwesLasya += dShare;
  });
  const net = round2(lasyaOwesDheeraj - dheerajOwesLasya);
  const paidOther = round2(totalAll - paidDAll - paidLAll);
  let title, text, tone;
  if (!all.length) {
    title = 'Settlement Summary';
    text = 'No marriage expenses logged yet.';
    tone = 'none';
  } else if (net > 0.009) {
    title = 'Settlement Pending';
    text = `Lasya owes Dheeraj ${formatMoney(net)}`;
    tone = 'lasya-owes';
  } else if (net < -0.009) {
    title = 'Settlement Pending';
    text = `Dheeraj owes Lasya ${formatMoney(Math.abs(net))}`;
    tone = 'dheeraj-owes';
  } else {
    title = 'Settled';
    text = 'All settled — nothing owed either way';
    tone = 'settled';
  }
  return {
    count: all.length,
    totalAll: round2(totalAll),
    shareDAll: round2(shareDAll),
    shareLAll: round2(shareLAll),
    paidDAll: round2(paidDAll),
    paidLAll: round2(paidLAll),
    paidOther,
    pctDAll: totalAll > 0 ? (shareDAll / totalAll) * 100 : 0,
    pctLAll: totalAll > 0 ? (shareLAll / totalAll) * 100 : 0,
    lasyaOwesDheeraj: round2(lasyaOwesDheeraj),
    dheerajOwesLasya: round2(dheerajOwesLasya),
    net,
    title,
    text,
    tone
  };
}

// ---------- Investments -----------------------------------------------------
export function investmentPhase(r) {
  const p = String((r && r.phase) || '').trim();
  if (p === 'Pre-Marriage' || p === 'Post-Marriage' || p === 'Real Estate') return p;
  if (r && String(r.category || '').trim().toLowerCase() === 'real estate') return 'Real Estate';
  if (r && String(r.type || '').trim() === 'Existing Holding') return 'Pre-Marriage';
  if (r && /pre[-\s]?marriage/i.test(String(r.notes || ''))) return 'Pre-Marriage';
  return 'Post-Marriage';
}

// Stock detail rows store Qty / Avg Cost / LTP in the Notes field, e.g.
// "Pre-Marriage | Stocks | Qty: 42 | Avg Cost: 556.32 | LTP: 457.00 | Source: INDstocks"
export function parseStockMeta(notes) {
  const text = String(notes || '');
  const read = (pattern) => {
    const m = pattern.exec(text);
    if (!m) return null;
    const n = Number(String(m[1]).replace(/,/g, ''));
    return Number.isFinite(n) ? n : null;
  };
  return {
    qty: read(/\bQty\s*:?\s*([\d,]+(?:\.\d+)?)/i),
    avg: read(/\bAvg(?:\s*Cost)?\s*:?\s*₹?\s*([\d,]+(?:\.\d+)?)/i),
    ltp: read(/\bLTP\s*:?\s*₹?\s*([\d,]+(?:\.\d+)?)/i),
    pnl: read(/\bP&L\s*:\s*([+-]?[\d,]+(?:\.\d+)?)/i),
    pnlPct: read(/\bP&L\s*%\s*:\s*([+-]?[\d,]+(?:\.\d+)?)/i)
  };
}

export function formatQty(n) {
  const num = Number(n);
  if (!Number.isFinite(num)) return '—';
  return num.toLocaleString('en-IN', { maximumFractionDigits: 4 });
}

export function portfolioCategoryLabel(category) {
  return PORTFOLIO_CATEGORY_LABELS[String(category || '')] || null;
}

export function isPortfolioRow(r) {
  return !!r && !!portfolioCategoryLabel(r.category);
}

export function portfolioGroupKey(r) {
  return `${investmentPhase(r)}::Portfolio::${String((r && r.category) || '')}`;
}

export function portfolioLabel(r) {
  return `${investmentPhase(r)} – ${portfolioCategoryLabel(r && r.category) || 'Portfolio'}`;
}

// Mutual fund detail rows store Folio / Units / NAV in the Notes field, e.g.
// "Pre-Marriage | Sub-category: Debt Funds | CAS: ... | Folio: 20218008 | Units: 1,563.736 | NAV: 68.3015 (24-Dec-2026) | ..."
export function parseFundMeta(notes) {
  const text = String(notes || '');
  const read = (pattern) => {
    const m = pattern.exec(text);
    if (!m) return null;
    const n = Number(String(m[1]).replace(/,/g, ''));
    return Number.isFinite(n) ? n : null;
  };
  const folioM = /\bFolio\s*:?\s*([A-Za-z0-9-]+)/i.exec(text);
  const navDateM = /\bNAV\s*:?\s*[\d,.]+\s*\(([^)]+)\)/i.exec(text);
  return {
    folio: folioM ? folioM[1].trim() : null,
    units: read(/\bUnits\s*:?\s*([\d,]+(?:\.\d+)?)/i),
    nav: read(/\bNAV\s*:?\s*₹?\s*([\d,]+(?:\.\d+)?)/i),
    navDate: navDateM ? navDateM[1].trim() : null
  };
}

// Assets with a funding breakdown store a machine-readable spec at the end of
// Notes, e.g. "... • FundSpec:DP~5000000~Dheeraj Parents~Cash|LN~4500000~Dheeraj~loan_lic_home_loan~LIC Home Loan"
// DP = down payment (paidBy/source), LN = loan component (borrower/loanId/lender).
export function parseFundSpec(notes) {
  const m = /FundSpec:([^\n]+)/i.exec(String(notes || ''));
  if (!m) return null;
  const out = { downPayment: null, loan: null };
  m[1].split('|').map(s => s.trim()).filter(Boolean).forEach(seg => {
    const f = seg.split('~').map(s => s.trim());
    const amount = Number(String(f[1] || '').replace(/[₹,\s]/g, '')) || 0;
    if (f[0] === 'DP') out.downPayment = { amount, paidBy: f[2] || '', source: f[3] || '' };
    else if (f[0] === 'LN') out.loan = { amount, borrower: f[2] || '', loanId: f[3] || '', source: f[4] || '' };
  });
  return (out.downPayment || out.loan) ? out : null;
}

// ---------- Future expense plans ----------------------------------------------
// The "Savings Breakdown" cell stores how a plan's saved amount is parked, as a
// compact spec: "SaveSpec:Savings / Current Account~200000|Fixed Deposit (FD)~300000".
// Each segment is vehicle~amount; vehicle names never contain ~ | or •.
export function parseSavingsSpec(raw) {
  const m = /SaveSpec:([^\n]+)/i.exec(String(raw || ''));
  if (!m) return [];
  return m[1].split('|').map(s => s.trim()).filter(Boolean).map(seg => {
    const idx = seg.lastIndexOf('~');
    if (idx < 0) return { vehicle: seg.replace(/[~|•]/g, '').trim(), amount: 0 };
    const vehicle = seg.slice(0, idx).replace(/[~|•]/g, '').trim();
    const amount = Number(String(seg.slice(idx + 1)).replace(/[₹,\s]/g, '')) || 0;
    return { vehicle, amount };
  }).filter(item => item.vehicle);
}

export function formatSavingsSpec(items = []) {
  const segs = (Array.isArray(items) ? items : [])
    .map(it => ({
      vehicle: String((it && it.vehicle) || '').replace(/[~|•]/g, '').trim(),
      amount: Number((it && it.amount) || 0) || 0
    }))
    .filter(it => it.vehicle && it.amount > 0)
    .map(it => `${it.vehicle}~${it.amount}`);
  return segs.length ? `SaveSpec:${segs.join('|')}` : '';
}

// Goal savings nodes — one segment per monthly contribution:
// "GoalSpec:2026-01~5000~Savings / Current Account~note|2026-02~5000~Fixed Deposit (FD)".
// date is YYYY-MM (may be empty for undated/legacy rows); vehicle is a
// savingsVehicles entry ('Savings / Current Account' = cash kept aside).
export function parseGoalSpec(raw) {
  const m = /GoalSpec:([^\n]+)/i.exec(String(raw || ''));
  if (!m) return [];
  return m[1].split('|').map(s => s.trim()).filter(Boolean).map(seg => {
    const parts = seg.split('~');
    const date = String(parts[0] || '').trim();
    const amount = Number(String(parts[1] || '').replace(/[₹,\s]/g, '')) || 0;
    const vehicle = String(parts[2] || '').replace(/[~|•]/g, '').trim();
    const note = parts.slice(3).join('~').replace(/[~|•]/g, ' ').replace(/\s+/g, ' ').trim();
    return { date, amount, vehicle, note };
  }).filter(it => it.amount > 0 || it.vehicle);
}

export function formatGoalSpec(items = []) {
  const segs = (Array.isArray(items) ? items : [])
    .map(it => ({
      date: String((it && it.date) || '').trim(),
      amount: Number((it && it.amount) || 0) || 0,
      vehicle: String((it && it.vehicle) || '').replace(/[~|•]/g, '').trim(),
      note: String((it && it.note) || '').replace(/[~|•]/g, ' ').replace(/\s+/g, ' ').trim()
    }))
    .filter(it => it.amount > 0 && it.vehicle)
    .map(it => `${it.date}~${it.amount}~${it.vehicle}${it.note ? `~${it.note}` : ''}`);
  return segs.length ? `GoalSpec:${segs.join('|')}` : '';
}

// ---------- Wealth 2050 projection config -------------------------------------
// The "Wealth 2050" sheet stores the calculator state as one spec string:
//   "ProjSpec:2027-01~300000~150000|mf~Mutual Funds~20619106~0~12|..."
// Segment 1 = startMonth~monthlyIncome~monthlyExpense; each later segment =
// assetKey~label~currentValue~monthlyInvested~returnPct.
const projSpecNum = (v) => {
  const n = Number(String(v == null ? '' : v).replace(/[₹,\s]/g, ''));
  return Number.isFinite(n) ? n : 0;
};
const projSpecClean = (v) => String(v == null ? '' : v).replace(/[~|•]/g, ' ').replace(/\s+/g, ' ').trim();

export function parseProjSpec(raw) {
  const m = /ProjSpec:([^\n]+)/i.exec(String(raw == null ? '' : raw));
  if (!m) return null;
  const segs = m[1].split('|').map(s => s.trim()).filter(Boolean);
  if (!segs.length) return null;
  const head = segs[0].split('~');
  const out = {
    startMonth: projSpecClean(head[0]),
    income: projSpecNum(head[1]),
    expense: projSpecNum(head[2]),
    assets: []
  };
  for (const seg of segs.slice(1)) {
    const p = seg.split('~');
    const label = projSpecClean(p[1]);
    const value = projSpecNum(p[2]);
    const monthly = projSpecNum(p[3]);
    const ret = projSpecNum(p[4]);
    if (!label && !(value || monthly || ret)) continue;
    out.assets.push({
      key: projSpecClean(p[0]) || label.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '') || `asset-${out.assets.length + 1}`,
      label,
      value,
      monthly,
      ret
    });
  }
  return out;
}

export function formatProjSpec(cfg = {}) {
  const src = cfg && typeof cfg === 'object' ? cfg : {};
  const head = [projSpecClean(src.startMonth), projSpecNum(src.income), projSpecNum(src.expense)].join('~');
  const assetSegs = (Array.isArray(src.assets) ? src.assets : [])
    .map(a => ({
      key: projSpecClean(a && a.key),
      label: projSpecClean(a && a.label),
      value: projSpecNum(a && a.value),
      monthly: projSpecNum(a && a.monthly),
      ret: projSpecNum(a && a.ret)
    }))
    .filter(a => a.label)
    .map(a => [a.key || a.label.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, ''), a.label, a.value, a.monthly, a.ret].join('~'));
  return `ProjSpec:${[head, ...assetSegs].join('|')}`;
}

// ---------- Wealth 2050 per-record specs ---------------------------------------
// The "Wealth 2050" sheet stores one workbook row per record:
//   Asset class: "ProjAsset:mf~Mutual Funds~2319938~12"   (key~label~value~ret)
//   Month log:   "ProjMonth:2027-01~300000~150000|mf~25000|gold~5000"
//                (month~income~expense|assetKey~invested|...)
const projSlug = (v) => projSpecClean(v).toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '');

export function parseProjAsset(raw) {
  const m = /ProjAsset:([^\n|]+)/i.exec(String(raw == null ? '' : raw));
  if (!m) return null;
  const p = m[1].split('~');
  const label = projSpecClean(p[1]);
  return {
    kind: 'asset',
    key: projSpecClean(p[0]) || projSlug(label) || 'asset',
    label,
    value: projSpecNum(p[2]),
    ret: projSpecNum(p[3])
  };
}

export function formatProjAsset(a = {}) {
  const src = a && typeof a === 'object' ? a : {};
  const label = projSpecClean(src.label);
  const key = projSpecClean(src.key) || projSlug(label) || 'asset';
  return `ProjAsset:${key}~${label}~${projSpecNum(src.value)}~${projSpecNum(src.ret)}`;
}

export function parseProjMonth(raw) {
  const m = /ProjMonth:([^\n]+)/i.exec(String(raw == null ? '' : raw));
  if (!m) return null;
  const segs = m[1].split('|').map(s => s.trim()).filter(Boolean);
  if (!segs.length) return null;
  const head = segs[0].split('~');
  const month = projSpecClean(head[0]);
  if (!/^\d{4}-\d{2}$/.test(month)) return null;
  const invested = {};
  for (const seg of segs.slice(1)) {
    const p = seg.split('~');
    const key = projSpecClean(p[0]);
    const amt = projSpecNum(p[1]);
    if (key) invested[key] = amt;
  }
  return { kind: 'month', month, income: projSpecNum(head[1]), expense: projSpecNum(head[2]), invested };
}

export function formatProjMonth(rec = {}) {
  const src = rec && typeof rec === 'object' ? rec : {};
  const month = projSpecClean(src.month);
  const head = [month, projSpecNum(src.income), projSpecNum(src.expense)].join('~');
  const inv = src.invested && typeof src.invested === 'object' ? src.invested : {};
  const segs = Object.keys(inv)
    .map(k => ({ key: projSpecClean(k), amt: projSpecNum(inv[k]) }))
    .filter(s => s.key && s.amt > 0)
    .map(s => `${s.key}~${s.amt}`);
  return `ProjMonth:${[head, ...segs].join('|')}`;
}

// Kind-aware entry parse: 'asset' | 'month' | 'scenario' (legacy) | null.
export function parseProjEntry(raw) {
  const s = String(raw == null ? '' : raw);
  if (/^ProjAsset:/i.test(s.trim())) return parseProjAsset(s);
  if (/^ProjMonth:/i.test(s.trim())) return parseProjMonth(s);
  if (/^ProjSpec:/i.test(s.trim())) return { kind: 'scenario', ...parseProjSpec(s) };
  return null;
}

// ---------- FIRE / retirement planning ---------------------------------------
// Monthly-compounding SIP solver: returns the initial monthly SIP (growing once
// a year at `growth`) needed to reach `target` in `years` years at `annualReturn`.
export function requiredMonthlySip({ target, years, annualReturn, growth } = {}) {
  const months = Math.round((Number(years) || 0) * 12);
  const goal = Number(target) || 0;
  if (!(goal > 0) || months <= 0) return 0;
  const i = Math.pow(1 + (Number(annualReturn) || 0), 1 / 12) - 1;
  const g = Math.pow(1 + (Number(growth) || 0), 1 / 12) - 1;
  let fvPerUnit = 0;
  for (let m = 1; m <= months; m++) {
    fvPerUnit += Math.pow(1 + g, m - 1) * Math.pow(1 + i, months - m);
  }
  return fvPerUnit > 0 ? goal / fvPerUnit : 0;
}

/**
 * FIRE corpus needed at retirement.
 *   - Today's monthly expense inflates at `inflation` until retirement, then the
 *     net SWP (expense minus other retirement income like rent) keeps inflating
 *     through retirement while the corpus earns `postRet`.
 *   - Corpus = PV of that growing withdrawal stream using the same monthly
 *     start-of-month withdrawals and monthly compounding as the SWP schedule,
 *     so the corpus depletes to zero at the end of the final retirement year.
 *   - `sipNeeded` = monthly SIP today (growing at inflation) at `preRet` return.
 */
export function computeFirePlan(opts = {}) {
  const currentYear = Number(opts.currentYear) || new Date().getFullYear();
  const monthlyExpense = Number(opts.monthlyExpense) || 0;
  const otherIncome = Number(opts.otherMonthlyIncome) || 0;
  const inflation = (Number(opts.inflationPct) || 0) / 100;
  const preRet = (Number(opts.preRetPct) || 0) / 100;
  const postRet = (Number(opts.postRetPct) || 0) / 100;
  const retirementYear = Math.round(Number(opts.retirementYear) || currentYear);
  const endYear = Math.round(Number(opts.endYear) || retirementYear);

  const yearsToRetire = Math.max(0, retirementYear - currentYear);
  const retirementYears = Math.max(1, endYear - retirementYear);
  const expenseAtRetireMonthly = monthlyExpense * Math.pow(1 + inflation, yearsToRetire);
  const otherAtRetireMonthly = otherIncome * Math.pow(1 + inflation, yearsToRetire);
  const netMonthlyAtRetire = Math.max(0, expenseAtRetireMonthly - otherAtRetireMonthly);
  const netAnnualAtRetire = netMonthlyAtRetire * 12;

  const rSwpMonthly = Math.pow(1 + postRet, 1 / 12) - 1;

  let corpusNeeded = 0;
  if (netAnnualAtRetire > 0) {
    // Discount each year's 12 start-of-month withdrawals at the monthly SWP
    // rate. This is the exact mirror of the monthly simulation below, so the
    // corpus depletes to zero at the end of the final retirement year.
    const monthlyDiscount = 1 / (1 + rSwpMonthly);
    let discount = 1;
    for (let y = 0; y < retirementYears; y++) {
      const monthly = (netAnnualAtRetire * Math.pow(1 + inflation, y)) / 12;
      for (let m = 0; m < 12; m++) {
        corpusNeeded += monthly * discount;
        discount *= monthlyDiscount;
      }
    }
  }

  const sipNeeded = corpusNeeded > 0
    ? requiredMonthlySip({ target: corpusNeeded, years: yearsToRetire, annualReturn: preRet, growth: inflation })
    : 0;

  // Monthly SWP simulation: each year withdraws that year's inflation-adjusted
  // monthly expense (start of month), remainder compounds at the post-retirement
  // return. corpusLeft shows what survives after the year's withdrawals.
  let swpBalance = corpusNeeded;
  const swpSchedule = [];
  for (let y = 0; y < retirementYears; y++) {
    const annual = netAnnualAtRetire * Math.pow(1 + inflation, y);
    const monthly = annual / 12;
    const corpusStart = swpBalance;
    for (let m = 0; m < 12; m++) swpBalance = (swpBalance - monthly) * (1 + rSwpMonthly);
    if (y === retirementYears - 1 && Math.abs(swpBalance) < 0.01) swpBalance = 0;
    swpSchedule.push({
      year: retirementYear + y,
      monthly,
      annual,
      corpusStart,
      corpusLeft: swpBalance
    });
  }

  return {
    currentYear, retirementYear, endYear, yearsToRetire, retirementYears,
    monthlyExpense, otherMonthlyIncome: otherIncome, inflationPct: inflation * 100,
    preRetPct: preRet * 100, postRetPct: postRet * 100,
    expenseAtRetireMonthly, otherAtRetireMonthly, netMonthlyAtRetire, netAnnualAtRetire,
    corpusNeeded, sipNeeded, swpSchedule
  };
}

// ---------- CorpusIQ projection engine ---------------------------------------
// Ported from index corpusiq.html: monthly-compounding SIP simulation across
// five asset sleeves (MF, FD, PPF, gold, REITs) with SIP step-up, CPI
// deflator, FD/PPF rate-decay paths, post-tax FD rates and XIRR.

export const DEFAULT_CORPUSIQ_MF_CATEGORIES = Object.freeze([
  { id: 'large_cap', category: 'Equity', name: 'Large-Cap Equity', weight: 25, cagr: 11.5 },
  { id: 'flexi_cap', category: 'Equity', name: 'Flexi-Cap Equity', weight: 20, cagr: 13.0 },
  { id: 'mid_cap', category: 'Equity', name: 'Mid-Cap Equity', weight: 15, cagr: 15.0 },
  { id: 'small_cap', category: 'Equity', name: 'Small-Cap Equity', weight: 10, cagr: 17.0 },
  { id: 'elss', category: 'Equity', name: 'ELSS Tax-Saver Equity', weight: 5, cagr: 12.5 },
  { id: 'thematic', category: 'Equity', name: 'Thematic & International Equity', weight: 0, cagr: 13.5 },
  { id: 'hybrid_baf', category: 'Hybrid', name: 'Balanced Advantage & Aggressive Hybrid', weight: 10, cagr: 10.5 },
  { id: 'debt_corp', category: 'Debt', name: 'Corporate Bond & PSU Debt', weight: 10, cagr: 7.2 },
  { id: 'debt_liquid', category: 'Debt', name: 'Liquid, Short-Duration & Gilt', weight: 5, cagr: 6.5 }
]);

// Weighted-average expected CAGR (percent) across the MF composition mix.
export function corpusIqMfCagr(categories = []) {
  const list = Array.isArray(categories) && categories.length ? categories : DEFAULT_CORPUSIQ_MF_CATEGORIES;
  const totalWeight = list.reduce((s, c) => s + (Number(c.weight) || 0), 0);
  if (totalWeight <= 0) return 0;
  const weighted = list.reduce((s, c) => s + ((Number(c.weight) || 0) * (Number(c.cagr) || 0)), 0);
  return weighted / totalWeight;
}

// Effective annual rate (percent) for a year under a decay path.
// mode: 'constant' | 'linear' (bps/yr glide) | 'step3' (3-year FD renewal
// blocks) | 'step5' (drop every 5 years). For step3/step5 the bps value is the
// annual glide, so a renewal/step drops bps * blockYears at once — matching the
// reference simulator's step5 rule and applying it to 3-year FD renewals.
export function corpusIqAnnualRate(yearIndex, startRate, floorRate, mode, decayBps) {
  const start = Number(startRate) || 0;
  const floor = Number(floorRate) || 0;
  const bps = Number(decayBps) || 0;
  if (mode === 'constant' || bps <= 0) return start;
  const dropPerStep = bps / 100; // bps -> percentage points
  const yr = Number(yearIndex) || 1;
  let raw;
  if (mode === 'step3') {
    const blocks = Math.floor((yr - 1) / 3);
    raw = start - blocks * dropPerStep * 3;
  } else if (mode === 'step5') {
    const blocks = Math.floor((yr - 1) / 5);
    raw = start - blocks * dropPerStep * 5;
  } else {
    raw = start - (yr - 1) * dropPerStep;
  }
  return Math.max(floor, raw);
}

// Newton-Raphson XIRR over [{ amount, t }] cashflows (t in years).
export function computeXirr(cashflows = []) {
  let rate = 0.10;
  for (let iter = 0; iter < 60; iter++) {
    let npv = 0, dNpv = 0;
    for (const cf of cashflows) {
      const t = cf.t;
      const denom = Math.pow(1 + rate, t);
      npv += cf.amount / denom;
      dNpv -= (t * cf.amount) / (denom * (1 + rate));
    }
    if (Math.abs(npv) < 1e-4) return rate * 100;
    if (Math.abs(dNpv) < 1e-10) break;
    const next = rate - npv / dNpv;
    rate = next <= -0.99 ? -0.5 : next > 5 ? 1.5 : next;
  }
  return rate * 100;
}

const CQ_MAX_HORIZON = 35;
const cqClampYears = (v, fallback = 25) => Math.min(CQ_MAX_HORIZON, Math.max(1, Math.round(Number(v) || fallback)));
const cqPct = (v) => (Number(v) || 0) / 100;

// opts (all rates in percent unless noted):
//   horizonYears, stepUpPct, inflationPct,
//   sip: { mf, fd, ppf, gold, reit } — year-1 monthly budget (₹). The FD share is
//   a monthly set-aside that is booked once a year as a lump-sum term deposit,
//   not a monthly FD contribution.
//   mfAnnualRate, goldAnnualRate, reitAnnualRate — expected CAGR %
//   ppf: { mode, start, floor, bps }, fd: { mode, termYears, start, floor, bps, taxSlab }
// Returns yearly rows + totals + XIRR. forceConstantRates ignores decay paths
// (used to isolate the rate-decay impact).
export function simulateCorpusIq(opts = {}) {
  const horizonYears = cqClampYears(opts.horizonYears);
  const stepUp = cqPct(opts.stepUpPct);
  const inflation = cqPct(opts.inflationPct);
  const sipIn = opts.sip || {};
  const baseSip = {
    mf: Math.max(0, Number(sipIn.mf) || 0),
    fd: Math.max(0, Number(sipIn.fd) || 0),
    ppf: Math.max(0, Number(sipIn.ppf) || 0),
    gold: Math.max(0, Number(sipIn.gold) || 0),
    reit: Math.max(0, Number(sipIn.reit) || 0)
  };
  const mfRate = cqPct(opts.mfAnnualRate);
  const goldRate = cqPct(opts.goldAnnualRate);
  const reitRate = cqPct(opts.reitAnnualRate);
  const forceConstant = !!opts.forceConstantRates;
  const ppf = opts.ppf || {};
  const fd = opts.fd || {};
  const ppfMode = forceConstant ? 'constant' : (ppf.mode || 'linear');
  const fdMode = forceConstant ? 'constant' : (fd.mode || 'step3');
  const fdTermYears = Math.max(1, Math.round(Number(fd.termYears) || (fdMode === 'step5' ? 5 : 3)));
  const fdTaxSlab = cqPct(fd.taxSlab);

  const rMF = Math.pow(1 + mfRate, 1 / 12) - 1;
  const rGold = Math.pow(1 + goldRate, 1 / 12) - 1;
  const rREIT = Math.pow(1 + reitRate, 1 / 12) - 1;

  let balMF = 0, balFD = 0, balPPF = 0, balGold = 0, balREIT = 0, cumInvested = 0;
  const cashflows = [];
  const yearlyRows = [];

  for (let yr = 1; yr <= horizonYears; yr++) {
    const mult = Math.pow(1 + stepUp, yr - 1);
    const sipMF = baseSip.mf * mult;
    const sipFDSetAside = baseSip.fd * mult;
    const sipPPF = baseSip.ppf * mult;
    const sipGold = baseSip.gold * mult;
    const sipREIT = baseSip.reit * mult;
    const totalMonthly = sipMF + sipFDSetAside + sipPPF + sipGold + sipREIT;
    const monthlySipExFd = sipMF + sipPPF + sipGold + sipREIT;
    const fdDepositThisYear = sipFDSetAside * 12;

    const ppfRatePct = corpusIqAnnualRate(yr, ppf.start, ppf.floor, ppfMode, ppf.bps);
    const fdGrossPct = corpusIqAnnualRate(yr, fd.start, fd.floor, fdMode, fd.bps);
    const fdNetPct = fdGrossPct * (1 - fdTaxSlab);
    const rPPF = Math.pow(1 + ppfRatePct / 100, 1 / 12) - 1;
    const rFD = Math.pow(1 + fdNetPct / 100, 1 / 12) - 1;

    // FD is a term deposit: pool the year's FD set-aside and book one annual
    // lump-sum deposit at the start of the plan year. It then compounds with
    // no monthly FD contributions.
    if (fdDepositThisYear > 0) {
      balFD += fdDepositThisYear;
      cumInvested += fdDepositThisYear;
      if (!forceConstant) cashflows.push({ amount: -fdDepositThisYear, t: yr - 1 });
    }

    for (let m = 1; m <= 12; m++) {
      balMF = (balMF + sipMF) * (1 + rMF);
      balFD = balFD * (1 + rFD);
      balPPF = (balPPF + sipPPF) * (1 + rPPF);
      balGold = (balGold + sipGold) * (1 + rGold);
      balREIT = (balREIT + sipREIT) * (1 + rREIT);
      cumInvested += monthlySipExFd;
      if (!forceConstant && monthlySipExFd > 0) {
        cashflows.push({ amount: -monthlySipExFd, t: ((yr - 1) * 12 + (m - 1)) / 12 });
      }
    }

    const totalNominal = balMF + balFD + balPPF + balGold + balREIT;
    yearlyRows.push({
      year: yr, monthlySip: totalMonthly, fdMonthlySetAside: sipFDSetAside,
      fdDepositThisYear, fdTermYears, cumInvested,
      ppfRatePct, fdGrossRatePct: fdGrossPct, fdNetRatePct: fdNetPct,
      balMF, balFD, balPPF, balGold, balREIT,
      totalNominal, totalReal: totalNominal / Math.pow(1 + inflation, yr)
    });
  }

  const finalNominal = balMF + balFD + balPPF + balGold + balREIT;
  let xirr = 0;
  if (!forceConstant && cumInvested > 0 && finalNominal > 0) {
    cashflows.push({ amount: finalNominal, t: horizonYears });
    xirr = computeXirr(cashflows);
  }
  const last = yearlyRows[yearlyRows.length - 1] || {};
  return {
    horizonYears, cumInvested, finalNominal,
    finalReal: last.totalReal || 0, xirr, yearlyRows,
    assetFinal: { mf: balMF, fd: balFD, ppf: balPPF, gold: balGold, reit: balREIT }
  };
}

// Binary-search the year-1 TOTAL monthly SIP that reaches targetCorpus at
// horizonYears, split across sleeves by `allocation` weights (same keys as
// simulateCorpusIq's sip). Returns { monthlySip, sim }.
export function solveCorpusIqSip({ targetCorpus, horizonYears, allocation = {}, engineOpts = {} } = {}) {
  const target = Number(targetCorpus) || 0;
  if (!(target > 0)) return { monthlySip: 0, sim: null };
  const years = cqClampYears(horizonYears);
  const alloc = allocation || {};
  const keys = ['mf', 'fd', 'ppf', 'gold', 'reit'];
  const totalAlloc = keys.reduce((s, k) => s + Math.max(0, Number(alloc[k]) || 0), 0);
  if (totalAlloc <= 0) return { monthlySip: 0, sim: null };
  const weights = Object.fromEntries(keys.map(k => [k, Math.max(0, Number(alloc[k]) || 0) / totalAlloc]));
  const simFor = (monthlyTotal) => simulateCorpusIq({
    ...engineOpts,
    horizonYears: years,
    sip: Object.fromEntries(keys.map(k => [k, monthlyTotal * weights[k]]))
  });
  let lo = 0, hi = 1000;
  while (simFor(hi).finalNominal < target && hi < 5e7) hi *= 2;
  for (let i = 0; i < 48; i++) {
    const mid = (lo + hi) / 2;
    if (simFor(mid).finalNominal < target) lo = mid; else hi = mid;
  }
  const monthlySip = hi;
  return { monthlySip, sim: simFor(monthlySip) };
}

// ---------------------------------------------------------------------------
// Multi-source CorpusIQ suggestion plan:
//   • Accumulation from currentYear up to retirementYear - 1: monthly SIPs
//     grow at stepUpPct and compound monthly in each sleeve at its own rate
//     path (MF/Gold/REIT CAGR, PPF glide). FD is different: it is not a monthly
//     contribution. Each year's FD budget (12 × the monthly set-aside) is
//     booked once at the start of the year as a lump-sum term deposit for the
//     selected 3- or 5-year tenure. Each FD lot locks its post-tax rate for the
//     term and renews at the then-prevailing stepped-down rate on maturity.
//   • Retirement from retirementYear through endYear - 1: contributions stop
//     completely and the inflation-linked net expense SWP is withdrawn from the
//     sleeves each month using either a pro-rata or waterfall redemption rule.
//   • Sleeve balances keep compounding monthly during redemption at their own
//     rate paths, so the year-by-year ledger and merged multi-source SWP are
//     internally consistent.
// opts: currentYear, retirementYear, endYear, monthlyExpense, otherMonthlyIncome,
//   inflationPct, stepUpPct, monthlySip + allocation {key: weight}, OR sip {key: ₹/mo},
//   mfAnnualRate, goldAnnualRate, reitAnnualRate,
//   ppf {mode,start,floor,bps}, fd {mode,termYears,start,floor,bps,taxSlab},
//   withdrawalMode: 'pro-rata' | 'waterfall', waterfallOrder: string[].
// Returns { rows, accumulationRows, retirementRows, retirementCorpus, ... }.
// ---------------------------------------------------------------------------
export const CORPUSIQ_SLEEVE_KEYS = Object.freeze(['mf', 'fd', 'ppf', 'gold', 'reit']);

export function simulateCorpusIqPlan(opts = {}) {
  const keys = CORPUSIQ_SLEEVE_KEYS;
  const nonFdKeys = keys.filter(k => k !== 'fd');
  const currentYear = Math.round(Number(opts.currentYear) || new Date().getFullYear());
  const retirementYear = Math.max(currentYear, Math.round(Number(opts.retirementYear) || currentYear));
  const endYear = Math.max(retirementYear, Math.round(Number(opts.endYear) || retirementYear));
  const yearsToRetire = Math.max(0, retirementYear - currentYear);
  const retirementYears = Math.max(1, endYear - retirementYear);

  const inflationPct = Number(opts.inflationPct) || 0;
  const inflation = inflationPct / 100;
  const stepUpPct = opts.stepUpPct == null ? inflationPct : (Number(opts.stepUpPct) || 0);
  const stepUp = stepUpPct / 100;
  const monthlyExpense = Math.max(0, Number(opts.monthlyExpense) || 0);
  const otherMonthlyIncome = Math.max(0, Number(opts.otherMonthlyIncome) || 0);
  const netMonthlyAtRetire = Math.max(0, monthlyExpense - otherMonthlyIncome) * Math.pow(1 + inflation, yearsToRetire);
  const netAnnualAtRetire = netMonthlyAtRetire * 12;

  // Base year-1 monthly budget split: explicit `sip` wins, otherwise allocate
  // the total monthly budget using the suggestion's sleeve weights. The FD
  // share is a monthly set-aside that becomes one annual term deposit.
  const allocationIn = opts.allocation || {};
  const allocTotal = keys.reduce((sum, k) => sum + Math.max(0, Number(allocationIn[k]) || 0), 0);
  const baseSip = {};
  if (opts.sip && typeof opts.sip === 'object') {
    for (const k of keys) baseSip[k] = Math.max(0, Number(opts.sip[k]) || 0);
  } else {
    const total = Math.max(0, Number(opts.monthlySip) || 0);
    for (const k of keys) {
      const weight = allocTotal > 0 ? Math.max(0, Number(allocationIn[k]) || 0) / allocTotal : 0;
      baseSip[k] = total * weight;
    }
  }
  const totalMonthlySip = keys.reduce((sum, k) => sum + baseSip[k], 0);

  const mfPct = Number(opts.mfAnnualRate) || 0;
  const goldPct = Number(opts.goldAnnualRate) || 0;
  const reitPct = Number(opts.reitAnnualRate) || 0;
  const ppf = { mode: 'linear', start: 7.1, floor: 4.5, bps: 10, ...(opts.ppf || {}) };
  const fd = { mode: 'step3', termYears: 3, start: 6.75, floor: 4.0, bps: 12, taxSlab: 30, ...(opts.fd || {}) };
  const fdTermYears = Math.max(1, Math.round(Number(fd.termYears) || (fd.mode === 'step5' ? 5 : 3)));
  const fdMode = fd.mode === 'linear' || fd.mode === 'constant'
    ? fd.mode
    : (fdTermYears === 5 ? 'step5' : 'step3');
  const fdTaxSlab = Math.max(0, Math.min(100, Number(fd.taxSlab) || 0)) / 100;

  const ratesForYear = (pathYear) => {
    const ppfRatePct = corpusIqAnnualRate(pathYear, ppf.start, ppf.floor, ppf.mode || 'linear', ppf.bps);
    const fdGrossRatePct = corpusIqAnnualRate(pathYear, fd.start, fd.floor, fdMode, fd.bps);
    const fdNetRatePct = fdGrossRatePct * (1 - fdTaxSlab);
    return {
      mfRatePct: mfPct,
      fdGrossRatePct,
      fdNetRatePct,
      ppfRatePct,
      goldRatePct: goldPct,
      reitRatePct: reitPct
    };
  };
  const monthlyRate = (annualPct) => Math.pow(1 + annualPct / 100, 1 / 12) - 1;
  const monthlyRatesFor = (rates) => ({
    mf: monthlyRate(rates.mfRatePct),
    fd: monthlyRate(rates.fdNetRatePct),
    ppf: monthlyRate(rates.ppfRatePct),
    gold: monthlyRate(rates.goldRatePct),
    reit: monthlyRate(rates.reitRatePct)
  });
  const zeroMap = () => ({ mf: 0, fd: 0, ppf: 0, gold: 0, reit: 0 });
  const sumMap = (m) => keys.reduce((sum, k) => sum + (Number(m[k]) || 0), 0);
  const copyMap = (m) => ({ mf: m.mf, fd: m.fd, ppf: m.ppf, gold: m.gold, reit: m.reit });

  // FD term-deposit lots. Each lot is a real lump-sum deposit with a fixed
  // rate locked for fdTermYears; matured lots renew at the current path rate.
  const fdLots = [];
  const makeFdLot = (amount, rateNetPct) => ({
    balance: amount,
    rateNetPct,
    monthlyRate: monthlyRate(rateNetPct),
    ageMonths: 0
  });
  const fdTotal = () => fdLots.reduce((sum, lot) => sum + lot.balance, 0);
  const fdActiveDeposits = () => fdLots.filter(lot => lot.balance > 1e-6).length;
  const fdWeightedNetPct = (fallback) => {
    const total = fdTotal();
    if (total <= 1e-9) return fallback;
    return fdLots.reduce((sum, lot) => sum + lot.balance * lot.rateNetPct, 0) / total;
  };
  const renewMaturedFd = (rates) => {
    const termMonths = fdTermYears * 12;
    for (const lot of fdLots) {
      if (lot.ageMonths >= termMonths) {
        lot.ageMonths = 0;
        lot.rateNetPct = rates.fdNetRatePct;
        lot.monthlyRate = monthlyRate(rates.fdNetRatePct);
      }
    }
  };
  const withdrawFd = (amount) => {
    let need = Math.max(0, Number(amount) || 0);
    let taken = 0;
    for (const lot of fdLots) {
      if (need <= 1e-9) break;
      if (!(lot.balance > 1e-9)) continue;
      const w = Math.min(lot.balance, need);
      lot.balance -= w;
      need -= w;
      taken += w;
    }
    return taken;
  };

  const bal = zeroMap();
  let cumInvested = 0;
  const cashflows = [];
  const accumulationRows = [];
  const retirementRows = [];

  const takeFromAsset = (k, amount) => {
    const req = Math.max(0, Number(amount) || 0);
    if (req <= 0) return 0;
    if (k === 'fd') {
      const taken = withdrawFd(Math.min(req, fdTotal()));
      bal.fd = fdTotal();
      return taken;
    }
    const taken = Math.min(Math.max(0, bal[k]), req);
    bal[k] -= taken;
    return taken;
  };

  for (let yi = 1; yi <= yearsToRetire; yi++) {
    const year = currentYear + yi - 1;
    const openingBalance = sumMap(bal);
    const mult = Math.pow(1 + stepUp, yi - 1);
    const sipThisYear = {};
    for (const k of keys) sipThisYear[k] = baseSip[k] * mult;
    const yearlySip = sumMap(sipThisYear);
    const rates = ratesForYear(yi);
    const rMonth = monthlyRatesFor(rates);

    // Existing FDs that completed their tenure renew at this year's rate.
    renewMaturedFd(rates);

    // FD is not a monthly SIP: pool the year's FD set-aside and book ONE
    // annual lump-sum term deposit at the start of the plan year.
    const fdMonthlySetAside = sipThisYear.fd;
    const fdDepositThisYear = fdMonthlySetAside * 12;
    if (fdDepositThisYear > 1e-9) {
      fdLots.push(makeFdLot(fdDepositThisYear, rates.fdNetRatePct));
      bal.fd = fdTotal();
      cumInvested += fdDepositThisYear;
      if (!opts.skipXirr) {
        cashflows.push({ amount: -fdDepositThisYear, t: yi - 1 });
      }
    }

    const nonFdMonthly = nonFdKeys.reduce((sum, k) => sum + sipThisYear[k], 0);
    for (let m = 1; m <= 12; m++) {
      for (const k of nonFdKeys) bal[k] = (bal[k] + sipThisYear[k]) * (1 + rMonth[k]);
      for (const lot of fdLots) {
        if (lot.balance > 0) lot.balance *= (1 + lot.monthlyRate);
        lot.ageMonths += 1;
      }
      bal.fd = fdTotal();
      cumInvested += nonFdMonthly;
      if (!opts.skipXirr && nonFdMonthly > 0) {
        cashflows.push({ amount: -nonFdMonthly, t: ((yi - 1) * 12 + (m - 1)) / 12 });
      }
    }

    accumulationRows.push({
      year, phase: 'Invest', planYearIndex: yi,
      openingBalance,
      sipMonthly: yearlySip,
      sipByAsset: copyMap(sipThisYear),
      fdMonthlySetAside,
      fdDepositThisYear,
      fdTenureYears: fdTermYears,
      fdActiveDeposits: fdActiveDeposits(),
      fdWeightedNetRatePct: fdWeightedNetPct(rates.fdNetRatePct),
      swpMonthly: 0,
      swpAnnual: 0,
      withdrawalByAsset: zeroMap(),
      withdrawnThisYear: 0,
      shortfall: 0,
      balances: copyMap(bal),
      totalCorpus: sumMap(bal),
      ...rates
    });
  }

  const retirementCorpus = sumMap(bal);
  let xirr = 0;
  if (!opts.skipXirr && cumInvested > 0 && retirementCorpus > 0 && yearsToRetire > 0) {
    cashflows.push({ amount: retirementCorpus, t: yearsToRetire });
    xirr = computeXirr(cashflows);
  }

  const withdrawalMode = opts.withdrawalMode === 'waterfall' ? 'waterfall' : 'pro-rata';
  const requestedOrder = Array.isArray(opts.waterfallOrder)
    ? opts.waterfallOrder
    : ['fd', 'ppf', 'gold', 'reit', 'mf'];
  const waterfallOrder = [];
  for (const k of [...requestedOrder, ...keys]) {
    if (keys.includes(k) && !waterfallOrder.includes(k)) waterfallOrder.push(k);
  }

  let totalWithdrawn = 0;
  let totalShortfall = 0;
  for (let ri = 1; ri <= retirementYears; ri++) {
    const year = retirementYear + ri - 1;
    const pathYear = yearsToRetire + ri;
    const openingBalance = sumMap(bal);
    const annualTarget = netAnnualAtRetire * Math.pow(1 + inflation, ri - 1);
    const monthlyTarget = annualTarget / 12;
    const rates = ratesForYear(pathYear);
    const rMonth = monthlyRatesFor(rates);
    const withdrawalByAsset = zeroMap();
    let yearWithdrawn = 0;
    let yearShortfall = 0;

    renewMaturedFd(rates);

    for (let m = 1; m <= 12; m++) {
      let need = monthlyTarget;
      if (withdrawalMode === 'waterfall') {
        for (const k of waterfallOrder) {
          if (need <= 1e-9) break;
          const w = takeFromAsset(k, need);
          withdrawalByAsset[k] += w;
          need -= w;
          yearWithdrawn += w;
        }
        yearShortfall += Math.max(0, need);
      } else {
        const total = sumMap(bal);
        if (total <= 1e-9) {
          yearShortfall += need;
        } else if (total <= need) {
          for (const k of keys) {
            const w = takeFromAsset(k, k === 'fd' ? bal.fd : bal[k]);
            withdrawalByAsset[k] += w;
            yearWithdrawn += w;
          }
          yearShortfall += need - total;
        } else {
          let remainingNeed = need;
          const active = keys.filter(k => bal[k] > 1e-9);
          for (let i = 0; i < active.length; i++) {
            const k = active[i];
            const w = i === active.length - 1
              ? Math.min(bal[k], remainingNeed)
              : Math.min(bal[k], need * bal[k] / total);
            const taken = takeFromAsset(k, w);
            withdrawalByAsset[k] += taken;
            yearWithdrawn += taken;
            remainingNeed -= taken;
          }
          if (remainingNeed > 1e-6) {
            for (const k of keys) {
              if (remainingNeed <= 1e-9) break;
              const w = takeFromAsset(k, Math.min(bal[k], remainingNeed));
              withdrawalByAsset[k] += w;
              yearWithdrawn += w;
              remainingNeed -= w;
            }
          }
          yearShortfall += Math.max(0, remainingNeed);
        }
      }
      // Withdrawals happen at the start of the month; the remaining balance
      // compounds monthly. FD lots compound at their own locked term rates.
      for (const k of nonFdKeys) bal[k] *= (1 + rMonth[k]);
      for (const lot of fdLots) {
        if (lot.balance > 0) lot.balance *= (1 + lot.monthlyRate);
        lot.ageMonths += 1;
      }
      bal.fd = fdTotal();
    }

    totalWithdrawn += yearWithdrawn;
    totalShortfall += yearShortfall;
    retirementRows.push({
      year, phase: 'Redeem', planYearIndex: pathYear,
      openingBalance,
      sipMonthly: 0,
      sipByAsset: zeroMap(),
      fdMonthlySetAside: 0,
      fdDepositThisYear: 0,
      fdTenureYears: fdTermYears,
      fdActiveDeposits: fdActiveDeposits(),
      fdWeightedNetRatePct: fdWeightedNetPct(rates.fdNetRatePct),
      swpMonthly: monthlyTarget,
      swpAnnual: annualTarget,
      withdrawalByAsset: copyMap(withdrawalByAsset),
      withdrawnThisYear: yearWithdrawn,
      shortfall: yearShortfall,
      balances: copyMap(bal),
      totalCorpus: sumMap(bal),
      ...rates
    });
  }

  const rows = [...accumulationRows, ...retirementRows];
  const finalBalance = sumMap(bal);
  return {
    currentYear, retirementYear, endYear,
    yearsToRetire, retirementYears,
    netMonthlyAtRetire, netAnnualAtRetire,
    inflationPct, stepUpPct,
    fdTermYears, fdMode,
    allocation: Object.fromEntries(keys.map(k => [k, allocTotal > 0 ? Math.max(0, Number(allocationIn[k]) || 0) / allocTotal * 100 : 0])),
    baseSip, totalMonthlySip,
    withdrawalMode, waterfallOrder,
    accumulationRows, retirementRows, rows,
    retirementCorpus, cumInvested, totalWithdrawn, totalShortfall,
    finalBalance, lastYear: rows.length ? rows[rows.length - 1].year : currentYear,
    xirr
  };
}

// Find the smallest year-1 monthly SIP that funds the merged multi-source SWP
// through the end year with no shortfall under the given sleeve rate paths.
// This is the sleeve-path exact sizing alternative to the flat FIRE target SIP.
export function solveCorpusIqPlanSip(opts = {}) {
  const base = { ...opts, skipXirr: true };
  delete base.monthlySip;
  delete base.sip;
  const tolerance = Math.max(1e-6, Number(opts.tolerance) || 1e-4);
  const evaluate = (monthlySip) => simulateCorpusIqPlan({ ...base, monthlySip });
  const zero = evaluate(0);
  if (zero.totalShortfall <= tolerance) return { monthlySip: 0, plan: zero };

  let lo = 0;
  let hi = Math.max(1, Number(opts.maxMonthlySip) || Number(opts.monthlySip) || 100000);
  let hiPlan = evaluate(hi);
  let guard = 0;
  while (hiPlan.totalShortfall > tolerance && guard++ < 30) {
    hi *= 2;
    hiPlan = evaluate(hi);
  }
  let bestSip = hi;
  for (let i = 0; i < 36; i++) {
    const mid = (lo + hi) / 2;
    const plan = evaluate(mid);
    if (plan.totalShortfall <= tolerance) {
      hi = mid;
      bestSip = mid;
    } else {
      lo = mid;
    }
  }
  return { monthlySip: bestSip, plan: evaluate(bestSip) };
}

// ---------- CorpusIQ FIRE suggestion presets --------------------------------
// Sleeve-level monthly-SIP allocation (percentages, sum = 100) per risk tier.
export const CORPUSIQ_ALLOCATION_PRESETS = Object.freeze({
  aggressive:   { mf: 70, fd: 8,  ppf: 6,  gold: 8,  reit: 8 },
  balanced:     { mf: 55, fd: 15, ppf: 12, gold: 10, reit: 8 },
  conservative: { mf: 40, fd: 20, ppf: 20, gold: 10, reit: 10 }
});

// MF composition weights per tier — ported from index corpusiq.html presets.
export const CORPUSIQ_MF_PRESETS = Object.freeze({
  aggressive:   { large_cap: 20, flexi_cap: 25, mid_cap: 25, small_cap: 15, elss: 5, thematic: 5, hybrid_baf: 5, debt_corp: 0, debt_liquid: 0 },
  balanced:     { large_cap: 25, flexi_cap: 20, mid_cap: 15, small_cap: 10, elss: 5, thematic: 0, hybrid_baf: 10, debt_corp: 10, debt_liquid: 5 },
  conservative: { large_cap: 25, flexi_cap: 10, mid_cap: 5, small_cap: 0, elss: 5, thematic: 0, hybrid_baf: 20, debt_corp: 20, debt_liquid: 15 }
});

// Build a tier's MF composition preset while preserving the user's editable
// expected-CAGR assumptions from the MF assumptions table.
export function corpusIqMfPresetCategories(name, customCategories = []) {
  const weights = CORPUSIQ_MF_PRESETS[name] || CORPUSIQ_MF_PRESETS.balanced;
  const custom = Array.isArray(customCategories) ? customCategories : [];
  return DEFAULT_CORPUSIQ_MF_CATEGORIES.map(c => {
    const saved = custom.find(row => row && (row.id === c.id || row.name === c.name));
    const cagr = saved && Number.isFinite(Number(saved.cagr)) ? Math.max(0, Number(saved.cagr)) : c.cagr;
    return { ...c, weight: weights[c.id] ?? c.weight, cagr };
  });
}

// Baseline risk tier from years to retirement: long horizon -> aggressive.
export function corpusIqRiskTierForHorizon(yearsToRetire = 0) {
  const y = Number(yearsToRetire) || 0;
  if (y >= 15) return 'aggressive';
  if (y >= 8) return 'balanced';
  return 'conservative';
}

// ---------- Loans -----------------------------------------------------------
export function loanDirectionLabel(direction) {
  return String(direction || '').trim() === 'Given' ? 'Given' : 'Taken';
}

export function paymentBelongsToLoan(payment, loan) {
  if (!payment || !loan) return false;
  if (payment.loanId && loan.id) return payment.loanId === loan.id;
  return String(payment.loanName || '') === String(loan.name || '');
}

export function loanForPayment(payment, loans = []) {
  if (!payment) return null;
  if (payment.loanId) {
    const byId = loans.find(l => l.id === payment.loanId);
    if (byId) return byId;
  }
  return loans.find(l => String(l.name || '') === String(payment.loanName || '')) || null;
}

// Outstanding principal = Principal − Σ Principal portion of payments.
export function computeLoanTotals(loan, allPayments = []) {
  const payments = (allPayments || []).filter(p => paymentBelongsToLoan(p, loan));
  const principal = Number(loan.principal) || 0;
  const totalPaid = payments.reduce((s, p) => s + (Number(p.amount) || 0), 0);
  const principalPaid = payments.reduce((s, p) => s + (Number(p.principal) || 0), 0);
  const interestPaid = payments.reduce((s, p) => s + (Number(p.interest) || 0), 0);
  const outstanding = Math.max(0, round2(principal - principalPaid));
  return { payments, principal, totalPaid, principalPaid, interestPaid, outstanding, closed: outstanding <= 0.009 };
}

// ---------- Liabilities -----------------------------------------------------
export function paymentBelongsToLiability(payment, liability) {
  if (!payment || !liability) return false;
  if (payment.liabilityId && liability.id) return payment.liabilityId === liability.id;
  return String(payment.liabilityName || '') === String(liability.name || '');
}

export function computeLiabilityTotals(liability, allPayments = []) {
  let principalPaid = 0;
  let interestPaid = 0;
  let count = 0;
  (allPayments || []).forEach(p => {
    if (!paymentBelongsToLiability(p, liability)) return;
    principalPaid += Number(p.principal) || 0;
    interestPaid += Number(p.interest) || 0;
    count++;
  });
  principalPaid = round2(principalPaid);
  interestPaid = round2(interestPaid);
  return {
    principalPaid,
    interestPaid,
    totalPaid: round2(principalPaid + interestPaid),
    count,
    outstanding: Number(liability.outstanding) || 0
  };
}

// Groups FY repayment components by fiscal year, sorted ascending by FY.
export function computeLiabilityFyTotals(payments = []) {
  const byFy = new Map();
  (payments || []).forEach(p => {
    const fy = parseFYInput(p.fy) || String(p.fy || '').trim() || 'Unknown';
    if (!byFy.has(fy)) byFy.set(fy, { principal: 0, interest: 0 });
    const bucket = byFy.get(fy);
    bucket.principal = round2(bucket.principal + (Number(p.principal) || 0));
    bucket.interest = round2(bucket.interest + (Number(p.interest) || 0));
  });
  return [...byFy.entries()]
    .map(([fy, v]) => ({ fy, principal: v.principal, interest: v.interest, total: round2(v.principal + v.interest) }))
    .sort((a, b) => a.fy.localeCompare(b.fy));
}

// ---------- Overview / aggregation ------------------------------------------
export function groupSum(arr, keyFn, valFn) {
  const map = {};
  (arr || []).forEach(item => {
    const k = keyFn(item) || 'Other';
    map[k] = (map[k] || 0) + (Number(valFn(item)) || 0);
  });
  return map;
}

export function computeOverview(state) {
  const income = state.income || [];
  const expenses = state.expenses || [];
  const marriageExpenses = state.marriageExpenses || [];
  const investments = state.investments || [];
  const loans = state.loans || [];
  const loanPayments = state.loanPayments || [];
  const liabilities = state.liabilities || [];

  const totalIncome = income.reduce((s, r) => s + (Number(r.amount) || 0), 0);
  const totalMarriage = marriageExpenses.reduce((s, r) => s + (Number(r.amount) || 0), 0);
  // Overview tracks income, expenses, assets and liabilities only. Marriage
  // expenses stay in their own ledger and are intentionally excluded here.
  const totalExpenses = expenses.reduce((s, r) => s + (Number(r.amount) || 0), 0);
  const preInvestments = investments.filter(r => investmentPhase(r) === 'Pre-Marriage');
  const postInvestments = investments.filter(r => investmentPhase(r) === 'Post-Marriage');
  const realEstateInvestments = investments.filter(r => investmentPhase(r) === 'Real Estate');
  const postInvested = postInvestments.reduce((s, r) => s + (Number(r.invested) || 0), 0);
  const preInvested = preInvestments.reduce((s, r) => s + (Number(r.invested) || 0), 0);
  const realEstateInvested = realEstateInvestments.reduce((s, r) => s + (Number(r.invested) || 0), 0);
  const realEstateValue = realEstateInvestments.reduce((s, r) => s + (Number(r.current) || 0), 0);
  // Post-Marriage + Real Estate are the real portfolio (Pre-Marriage rows mirror
  // the same holdings as a benchmark), so totals exclude the Pre-Marriage copy.
  const totalInvested = postInvested + realEstateInvested;
  const portfolioValue = postInvestments.reduce((s, r) => s + (Number(r.current) || 0), 0) + realEstateValue;
  const netCashflow = totalIncome - totalExpenses;
  const savingsRate = totalIncome > 0 ? (netCashflow / totalIncome) * 100 : 0;
  const investmentRate = totalIncome > 0 ? (postInvested / totalIncome) * 100 : 0;
  const gain = portfolioValue - totalInvested;
  const gainPct = totalInvested > 0 ? (gain / totalInvested) * 100 : 0;

  const liabilitiesOutstanding = liabilities.reduce((s, l) => s + (Number(l.outstanding) || 0), 0);
  let outstandingTaken = 0;
  let outstandingGiven = 0;
  let emiOutflow = 0;
  loans.forEach(l => {
    const t = computeLoanTotals(l, loanPayments);
    if (loanDirectionLabel(l.direction) === 'Given') {
      outstandingGiven += t.outstanding;
    } else {
      outstandingTaken += t.outstanding;
      if (!t.closed) emiOutflow += Number(l.emi) || 0;
    }
  });
  const totalLiabilitiesOutstanding = round2(liabilitiesOutstanding + outstandingTaken);
  const latestAsOf = liabilities.map(l => normalizeMonthValue(l.asOf)).filter(Boolean).sort().pop() || '';
  return {
    totalIncome,
    totalMarriage,
    totalExpenses,
    netCashflow,
    savingsRate,
    investmentRate,
    postInvested,
    preInvested,
    realEstateInvested,
    realEstateValue,
    totalInvested,
    portfolioValue,
    gain,
    gainPct,
    preCount: preInvestments.length,
    postCount: postInvestments.length,
    realEstateCount: realEstateInvestments.length,
    liabilitiesOutstanding: round2(liabilitiesOutstanding),
    outstandingTaken: round2(outstandingTaken),
    outstandingGiven: round2(outstandingGiven),
    emiOutflow: round2(emiOutflow),
    totalLiabilitiesOutstanding,
    latestAsOf
  };
}
