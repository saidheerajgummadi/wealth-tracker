// ---------------------------------------------------------------------------
// Data model, ledger configuration and state mutations (operations).
//
// Every user action becomes a semantic Op:
//   { opId, kind: 'add'|'update'|'delete'|'setLists'|'import', ledger, entry, targetId,
//     lists, data, actor: {name,email,login}, at, target }
//
// Ops are applied locally first (optimistic UI), queued in localStorage and
// replayed onto the latest remote workbook. Audit Log events carry the opId as
// Event ID, which makes replay idempotent even after a lost response.
// ---------------------------------------------------------------------------

import {
  DEFAULT_LISTS, DEFAULT_LIABILITY_SEED, LIST_KEYS, SCHEMA_VERSION, STALE_SESSION_MS
} from './config.js';
import {
  formatFY, formatINR2, formatMonthLabel, formatDuration, minutesBetween, makeId,
  normalizeFY, normalizeMonthValue, round2, toDateOnly, toIsoTimestamp,
  investmentPhase, loanDirectionLabel, paymentBelongsToLoan, paymentBelongsToLiability,
  parseProjEntry
} from './utils.js';

// ---------- Ledger configuration -------------------------------------------
// Fields mirror the original tracker's JS entry objects (and form inputs).
// Loan / Liability / Liability Payment IDs are native sheet ID columns; the
// others get a hidden "Entry ID" column appended in the workbook.
export const LEDGER_CONFIG = {
  income: {
    key: 'income', type: 'income', sheetName: 'Income', title: 'Income', singular: 'income entry',
    idPrefix: 'inc', opAdd: 'Add Income', opDelete: 'Delete Income', dateField: 'date',
    fields: ['date', 'owner', 'source', 'description', 'amount', 'notes'],
    numbers: ['amount'], money: ['amount'], dates: ['date'], nativeId: false, hasPhase: false
  },
  expenses: {
    key: 'expenses', type: 'expense', sheetName: 'Expenses', title: 'Expenses', singular: 'expense',
    idPrefix: 'exp', opAdd: 'Add Expense', opDelete: 'Delete Expense', dateField: 'date',
    fields: ['date', 'tier', 'category', 'item', 'owner', 'amount', 'mode', 'notes'],
    numbers: ['amount'], money: ['amount'], dates: ['date'], nativeId: false, hasPhase: false
  },
  marriageExpenses: {
    key: 'marriageExpenses', type: 'marriage', sheetName: 'Marriage Expenses', title: 'Marriage Expenses', singular: 'marriage expense',
    idPrefix: 'mar', opAdd: 'Add Marriage Expense', opDelete: 'Delete Marriage Expense', dateField: 'date',
    fields: ['date', 'whoseExpense', 'event', 'type', 'description', 'paidBy', 'amount', 'dheerajShare', 'lasyaShare', 'notes'],
    numbers: ['amount', 'dheerajShare', 'lasyaShare'], money: ['amount', 'dheerajShare', 'lasyaShare'], dates: ['date'], nativeId: false, hasPhase: false
  },
  investments: {
    key: 'investments', type: 'investment', sheetName: 'Investments', title: 'Investments', singular: 'investment',
    idPrefix: 'inv', opAdd: 'Add Investment', opDelete: 'Delete Investment', opUpdate: 'Update Investment', dateField: 'date',
    fields: ['date', 'asset', 'platform', 'owner', 'category', 'type', 'phase', 'invested', 'current', 'notes'],
    numbers: ['invested', 'current'], money: ['invested', 'current'], dates: ['date'], nativeId: false, hasPhase: true
  },
  loans: {
    key: 'loans', type: 'loan', sheetName: 'Loans', title: 'Loans', singular: 'loan',
    idPrefix: 'loan', opAdd: 'Add Loan', opDelete: 'Delete Loan', opUpdate: 'Update Loan', dateField: 'startDate',
    fields: ['id', 'name', 'direction', 'counterparty', 'owner', 'principal', 'rate', 'emi', 'startDate', 'tenure', 'notes'],
    numbers: ['principal', 'rate', 'emi', 'tenure'], money: ['principal', 'emi'], dates: ['startDate'], nativeId: true, hasPhase: false
  },
  loanPayments: {
    key: 'loanPayments', type: 'loanPayment', sheetName: 'Loan Payments', title: 'Loan Payments', singular: 'loan payment',
    idPrefix: 'lpmt', opAdd: 'Add Loan Payment', opDelete: 'Delete Loan Payment', dateField: 'date',
    fields: ['date', 'loanId', 'loanName', 'amount', 'principal', 'interest', 'mode', 'paidBy', 'notes'],
    numbers: ['amount', 'principal', 'interest'], money: ['amount', 'principal', 'interest'], dates: ['date'], nativeId: false, hasPhase: false
  },
  liabilities: {
    key: 'liabilities', type: 'liability', sheetName: 'Liabilities', title: 'Liabilities', singular: 'liability',
    idPrefix: 'lia', opAdd: 'Add Liability', opDelete: 'Delete Liability', opUpdate: 'Update Liability', dateField: null,
    fields: ['id', 'name', 'type', 'lender', 'owner', 'outstanding', 'asOf', 'notes'],
    numbers: ['outstanding'], money: ['outstanding'], dates: [], nativeId: true, hasPhase: false
  },
  liabilityPayments: {
    key: 'liabilityPayments', type: 'liabilityPayment', sheetName: 'Liability Payments', title: 'Liability Payments', singular: 'FY repayment summary',
    idPrefix: 'liap', opAdd: 'Add Liability Payment', opDelete: 'Delete Liability Payment', dateField: null,
    fields: ['id', 'liabilityId', 'liabilityName', 'fy', 'principal', 'interest', 'notes'],
    numbers: ['principal', 'interest'], money: ['principal', 'interest'], dates: [], nativeId: true, hasPhase: false
  },
  futurePlans: {
    key: 'futurePlans', type: 'futurePlan', sheetName: 'Future Plans', title: 'Future Expense Plans', singular: 'future plan',
    idPrefix: 'plan', opAdd: 'Add Future Plan', opDelete: 'Delete Future Plan', opUpdate: 'Update Future Plan', dateField: 'targetDate',
    fields: ['name', 'owner', 'budget', 'saved', 'targetDate', 'savings', 'monthlySavings', 'savingsStart', 'notes'],
    numbers: ['budget', 'saved', 'monthlySavings'], money: ['budget', 'saved', 'monthlySavings'], dates: ['targetDate'], nativeId: false, hasPhase: false
  },
  wealthProjection: {
    key: 'wealthProjection', type: 'wealthProjection', sheetName: 'Wealth 2050', title: 'Wealth 2050 Projection', singular: 'projection config',
    idPrefix: 'proj', opAdd: 'Save Wealth 2050', opDelete: 'Delete Wealth 2050 Projection', opUpdate: 'Update Wealth 2050',
    fields: ['name', 'config', 'notes'],
    numbers: [], money: [], dates: [], nativeId: false, hasPhase: false
  }
};

export const LEDGER_KEYS = Object.keys(LEDGER_CONFIG);
export const LEDGER_BY_TYPE = Object.fromEntries(Object.values(LEDGER_CONFIG).map(c => [c.type, c]));

// Fields that are not per-ledger business columns but kept on entries.
export const AUDIT_FIELDS = ['updatedBy', 'updatedAt'];

function toNumber(value) {
  if (typeof value === 'number') return Number.isFinite(value) ? value : 0;
  if (value == null) return 0;
  const cleaned = String(value).replace(/[₹,\s]/g, '').replace(/^\((.*)\)$/, '-$1');
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : 0;
}

function cloneJson(value) {
  return JSON.parse(JSON.stringify(value));
}

// ---------- Lists -----------------------------------------------------------
export function normalizeLists(input, base = DEFAULT_LISTS) {
  const out = {};
  const source = input && typeof input === 'object' ? input : {};
  for (const key of LIST_KEYS) {
    const fallbackRaw = Array.isArray(base && base[key]) && base[key].length ? base[key] : DEFAULT_LISTS[key];
    const fallback = fallbackRaw.map(v => String(v).trim()).filter(Boolean);
    const raw = source[key];
    if (Array.isArray(raw)) {
      const seen = new Set();
      const cleaned = [];
      for (const item of raw) {
        const text = String(item ?? '').trim();
        if (text && !seen.has(text)) { seen.add(text); cleaned.push(text); }
      }
      out[key] = cleaned.length ? cleaned : fallback;
    } else {
      out[key] = fallback;
    }
  }
  return out;
}

// ---------- Entry normalisation ---------------------------------------------
export function normalizeEntry(ledger, raw = {}) {
  const cfg = LEDGER_CONFIG[ledger];
  if (!cfg) throw new Error(`Unknown ledger: ${ledger}`);
  const source = raw && typeof raw === 'object' ? raw : {};
  const out = { id: String(source.id ?? '').trim() };
  for (const field of cfg.fields) {
    if (field === 'id') continue;
    if (cfg.numbers.includes(field)) {
      let n = toNumber(source[field]);
      if (cfg.money.includes(field)) n = round2(n);
      if (field === 'tenure') n = Math.max(0, Math.round(n));
      if (field === 'rate') n = Math.max(0, n);
      out[field] = n;
    } else if (cfg.dates.includes(field)) {
      out[field] = toDateOnly(source[field]);
    } else {
      out[field] = String(source[field] ?? '').trim();
    }
  }
  if (ledger === 'investments') {
    const rawPhase = String(source.phase ?? '').trim();
    if (/^pre/i.test(rawPhase)) out.phase = 'Pre-Marriage';
    else if (/^post/i.test(rawPhase)) out.phase = 'Post-Marriage';
    else if (/^real/i.test(rawPhase)) out.phase = 'Real Estate';
    else out.phase = investmentPhase({ ...source, phase: '' });
  }
  if (ledger === 'loans') {
    out.direction = String(source.direction || '').trim().toLowerCase() === 'given' ? 'Given' : 'Taken';
  }
  if (ledger === 'liabilities') {
    out.asOf = normalizeMonthValue(source.asOf);
    if (!out.type) out.type = 'Debt';
  }
  if (ledger === 'liabilityPayments') {
    out.fy = normalizeFY(source.fy);
  }
  if (ledger === 'loanPayments' && !out.paidBy) {
    out.paidBy = out.amount >= 50000 ? 'Dheeraj Parents' : 'Dheeraj';
  }
  return out;
}

function withStamps(entry, raw) {
  entry.updatedBy = String((raw && raw.updatedBy) ?? '').trim();
  entry.updatedAt = toIsoTimestamp(raw && raw.updatedAt);
  return entry;
}

export function normalizeAccessRow(raw = {}) {
  const statusRaw = String(raw.status ?? '').trim();
  return {
    sessionId: String(raw.sessionId ?? '').trim(),
    user: String(raw.user ?? '').trim(),
    email: String(raw.email ?? '').trim(),
    loginAt: toIsoTimestamp(raw.loginAt),
    lastSeenAt: toIsoTimestamp(raw.lastSeenAt),
    timeSpent: String(raw.timeSpent ?? '0s').trim() || '0s',
    timeSpentMinutes: Math.max(0, Number(raw.timeSpentMinutes) || 0),
    status: statusRaw.toLowerCase() === 'active' ? 'Active' : (statusRaw ? statusRaw : 'Ended')
  };
}

export function normalizeAuditRow(raw = {}) {
  return {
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
}

// ---------- Work construction ------------------------------------------------
export function createInitialWork() {
  const seedLiabilities = DEFAULT_LIABILITY_SEED.liabilities.map(r => withStamps(normalizeEntry('liabilities', r), {}));
  const seedPayments = DEFAULT_LIABILITY_SEED.liabilityPayments.map(r => withStamps(normalizeEntry('liabilityPayments', r), {}));
  return {
    schemaVersion: SCHEMA_VERSION,
    lists: cloneJson(DEFAULT_LISTS),
    income: [],
    expenses: [],
    marriageExpenses: [],
    investments: [],
    loans: [],
    loanPayments: [],
    liabilities: seedLiabilities,
    liabilityPayments: seedPayments,
    futurePlans: [],
    wealthProjection: [],
    accessLog: [],
    auditLog: []
  };
}

// Produces a complete, validated work object from an arbitrary snapshot.
export function hydrateWork(raw) {
  const base = createInitialWork();
  const source = raw && typeof raw === 'object' ? raw : {};
  const work = {
    schemaVersion: SCHEMA_VERSION,
    lists: normalizeLists(source.lists, base.lists),
    income: [], expenses: [], marriageExpenses: [], investments: [], loans: [], loanPayments: [],
    liabilities: base.liabilities, liabilityPayments: base.liabilityPayments, futurePlans: [], wealthProjection: [],
    accessLog: Array.isArray(source.accessLog) ? source.accessLog.map(normalizeAccessRow) : [],
    auditLog: Array.isArray(source.auditLog) ? source.auditLog.map(normalizeAuditRow) : []
  };
  for (const ledger of LEDGER_KEYS) {
    if (Array.isArray(source[ledger])) {
      const cfg = LEDGER_CONFIG[ledger];
      const seen = new Set();
      work[ledger] = source[ledger].map((rawEntry, i) => {
        const entry = withStamps(normalizeEntry(ledger, rawEntry), rawEntry);
        if (!entry.id || seen.has(entry.id)) entry.id = `${cfg.idPrefix}_restored_${i + 1}`;
        seen.add(entry.id);
        return entry;
      });
    }
  }
  return work;
}

// Merge a parseWorkbook() result (partial sheets) into a full work object.
// Ledgers / sheet logs absent from the parsed workbook keep the base values.
export function parsedToWork(parsed, base = createInitialWork()) {
  const work = hydrateWork(base);
  const source = parsed && typeof parsed === 'object' ? parsed : {};
  const ledgers = source.ledgers || {};
  for (const ledger of LEDGER_KEYS) {
    if (Array.isArray(ledgers[ledger])) {
      const cfg = LEDGER_CONFIG[ledger];
      const seen = new Set();
      work[ledger] = ledgers[ledger].map((rawEntry, i) => {
        const entry = withStamps(normalizeEntry(ledger, rawEntry), rawEntry);
        if (!entry.id || seen.has(entry.id)) entry.id = `${cfg.idPrefix}_legacy_${i + 1}`;
        seen.add(entry.id);
        return entry;
      });
    }
  }
  if (source.lists && typeof source.lists === 'object') {
    work.lists = normalizeLists(source.lists, work.lists);
  }
  if (Array.isArray(source.accessLog)) work.accessLog = source.accessLog.map(normalizeAccessRow);
  if (Array.isArray(source.auditLog)) work.auditLog = source.auditLog.map(normalizeAuditRow);
  return work;
}

// Build the partial import payload from a parsed workbook for an import op.
// Only sheets present in the parsed workbook are included so an older export
// (for example a legacy Google Sheets export without Liabilities) never wipes
// the opening liability seed or any other ledger that is not in the file.
export function buildImportData(parsed, baseWork) {
  const data = {};
  const ledgers = (parsed && parsed.ledgers) || {};
  for (const ledger of LEDGER_KEYS) {
    if (Array.isArray(ledgers[ledger])) {
      const cfg = LEDGER_CONFIG[ledger];
      const seen = new Set();
      data[ledger] = ledgers[ledger].map((rawEntry, i) => {
        const entry = withStamps(normalizeEntry(ledger, rawEntry), rawEntry);
        if (!entry.id || seen.has(entry.id)) entry.id = `${cfg.idPrefix}_imp_${i + 1}`;
        seen.add(entry.id);
        return entry;
      });
    }
  }
  if (parsed && parsed.lists && typeof parsed.lists === 'object') {
    const overrides = {};
    for (const key of LIST_KEYS) {
      if (Array.isArray(parsed.lists[key]) && parsed.lists[key].length) overrides[key] = parsed.lists[key];
    }
    if (Object.keys(overrides).length) {
      data.lists = normalizeLists({ ...(baseWork && baseWork.lists), ...overrides }, baseWork && baseWork.lists);
    }
  }
  return data;
}

// ---------- Entry summaries (used in Audit Log descriptions) ----------------
function auditSheetName(ledger, entry) {
  if (ledger === 'investments') {
    const phase = investmentPhase(entry);
    if (phase === 'Pre-Marriage') return 'Pre-Marriage Assets';
    if (phase === 'Real Estate') return 'Real Estate Assets';
    return 'Post-Marriage Assets';
  }
  return (LEDGER_CONFIG[ledger] && LEDGER_CONFIG[ledger].sheetName) || ledger;
}

export function summarizeEntry(ledger, entry = {}) {
  const e = entry;
  switch (ledger) {
    case 'income':
      return `Income "${e.description || 'Untitled'}" of ${formatINR2(e.amount)} from ${e.source || '—'} (${e.owner || '—'})`;
    case 'expenses':
      return `Expense "${e.item || 'Untitled'}" of ${formatINR2(e.amount)} (${e.category || '—'} / ${e.tier || '—'}, paid by ${e.owner || '—'})`;
    case 'marriageExpenses':
      return `Marriage expense "${e.description || e.type || 'Untitled'}" of ${formatINR2(e.amount)} (${e.event || '—'} / ${e.type || '—'}, paid by ${e.paidBy || '—'})`;
    case 'investments':
      return `Investment "${e.asset || 'Untitled'}" of ${formatINR2(e.invested)} invested, current ${formatINR2(e.current)} (${e.category || '—'}, ${investmentPhase(e)})`;
    case 'loans':
      return `Loan "${e.name || 'Untitled'}" (${loanDirectionLabel(e.direction)} ${e.direction === 'Given' ? 'to' : 'from'} ${e.counterparty || '—'}) with principal ${formatINR2(e.principal)}`;
    case 'loanPayments':
      return `Loan payment of ${formatINR2(e.amount)} on "${e.loanName || 'Unknown loan'}" (principal ${formatINR2(e.principal)}, interest ${formatINR2(e.interest)})`;
    case 'liabilities':
      return `Liability "${e.name || 'Untitled'}" with ${formatINR2(e.outstanding)} outstanding as of ${formatMonthLabel(e.asOf)}`;
    case 'liabilityPayments':
      return `${formatFY(e.fy)} repayment summary for "${e.liabilityName || 'Unknown liability'}" (principal ${formatINR2(e.principal)}, interest ${formatINR2(e.interest)})`;
    case 'futurePlans':
      return `Future plan "${e.name || 'Untitled'}" — budget ${formatINR2(e.budget)}, saved ${formatINR2(e.saved)}${e.targetDate ? `, target ${e.targetDate}` : ''}`;
    case 'wealthProjection': {
      const cfg = parseProjEntry(e.config);
      if (cfg && cfg.kind === 'asset') return `Wealth 2050 asset class "${cfg.label || e.name || 'Untitled'}" (value ${formatINR2(cfg.value)}, return ${cfg.ret}%)`;
      if (cfg && cfg.kind === 'month') {
        const inv = cfg.invested && typeof cfg.invested === 'object' ? Object.values(cfg.invested).reduce((s, v) => s + (Number(v) || 0), 0) : 0;
        return `Wealth 2050 month ${formatMonthLabel(cfg.month)} — income ${formatINR2(cfg.income)}, expense ${formatINR2(cfg.expense)}, invested ${formatINR2(inv)}`;
      }
      return `Wealth 2050 projection config "${e.name || 'Untitled'}"`;
    }
    default:
      return `${ledger} entry`;
  }
}

function listCountsSummary(lists = {}) {
  return LIST_KEYS.map(key => `${key}: ${(lists[key] || []).length}`).join(', ');
}

function dataCountsSummary(data = {}) {
  const parts = [];
  for (const ledger of LEDGER_KEYS) {
    if (Array.isArray(data[ledger])) parts.push(`${LEDGER_CONFIG[ledger].title}: ${data[ledger].length}`);
  }
  if (data.lists) parts.push('Categories & Lists');
  return parts.join(', ');
}

// ---------- applyOperation ---------------------------------------------------
/**
 * Applies a semantic operation to a work object in place.
 * Idempotent by op.opId (checked against Audit Log Event IDs).
 * Returns { applied, reason?, auditEvent?, entry?, removedTargets? }.
 */
export function applyOperation(work, op, { now = new Date().toISOString(), recordAudit = true } = {}) {
  if (!work || typeof work !== 'object') return { applied: false, reason: 'invalid-work' };
  if (!op || typeof op !== 'object') return { applied: false, reason: 'invalid-op' };

  for (const key of LEDGER_KEYS) if (!Array.isArray(work[key])) work[key] = [];
  if (!Array.isArray(work.accessLog)) work.accessLog = [];
  if (!Array.isArray(work.auditLog)) work.auditLog = [];
  if (!work.lists || typeof work.lists !== 'object') work.lists = cloneJson(DEFAULT_LISTS);

  const opId = String(op.opId || '').trim();
  if (opId && work.auditLog.some(ev => ev && ev.eventId === opId)) {
    return { applied: false, reason: 'duplicate-op', duplicate: true };
  }

  const nowIso = toIsoTimestamp(now) || new Date().toISOString();
  const at = toIsoTimestamp(op.at) || nowIso;
  const actor = {
    name: String((op.actor && op.actor.name) || 'Local').trim() || 'Local',
    email: String((op.actor && op.actor.email) || '').trim(),
    login: String((op.actor && op.actor.login) || '').trim()
  };
  const stampBy = actor.email || actor.name;

  const makeAudit = (action, ledger, entryId, description, details) => ({
    eventId: opId || makeId('evt'),
    timestamp: at,
    user: actor.name,
    email: actor.email,
    action,
    ledger,
    entryId: entryId || '',
    description: description || '',
    details: details || ''
  });

  // ----- add ---------------------------------------------------------------
  if (op.kind === 'add') {
    const cfg = LEDGER_CONFIG[op.ledger];
    if (!cfg) return { applied: false, reason: 'unknown-ledger' };
    const rawEntry = op.entry && typeof op.entry === 'object' ? op.entry : {};
    const entry = normalizeEntry(op.ledger, rawEntry);
    entry.id = String(rawEntry.id || entry.id || '').trim() || makeId(cfg.idPrefix);
    const list = work[cfg.key];
    if (list.some(e => e.id === entry.id)) return { applied: false, reason: 'duplicate-entry' };
    entry.updatedBy = stampBy;
    entry.updatedAt = at;
    list.unshift(entry);
    const auditEvent = recordAudit
      ? makeAudit(cfg.opAdd, auditSheetName(cfg.key, entry), entry.id, `Added ${summarizeEntry(cfg.key, entry)}`, `Entry ID: ${entry.id}`)
      : null;
    if (auditEvent) work.auditLog.push(auditEvent);
    return { applied: true, entry, auditEvent };
  }

  // ----- delete ------------------------------------------------------------
  if (op.kind === 'delete') {
    const cfg = LEDGER_CONFIG[op.ledger];
    if (!cfg) return { applied: false, reason: 'unknown-ledger' };
    const targetId = String(op.targetId ?? op.entryId ?? (op.entry && op.entry.id) ?? '').trim();
    const list = work[cfg.key];
    const idx = targetId ? list.findIndex(e => e.id === targetId) : -1;
    if (idx < 0) return { applied: false, reason: 'not-found' };
    const target = list[idx];
    const removedTargets = [target];
    let linkedNote = '';

    if (op.ledger === 'loans') {
      const linked = work.loanPayments.filter(p => paymentBelongsToLoan(p, target));
      if (linked.length) {
        work.loanPayments = work.loanPayments.filter(p => !paymentBelongsToLoan(p, target));
        removedTargets.push(...linked);
        linkedNote = ` + ${linked.length} linked loan payment${linked.length === 1 ? '' : 's'}`;
      }
    } else if (op.ledger === 'liabilities') {
      const linked = work.liabilityPayments.filter(p => paymentBelongsToLiability(p, target));
      if (linked.length) {
        work.liabilityPayments = work.liabilityPayments.filter(p => !paymentBelongsToLiability(p, target));
        removedTargets.push(...linked);
        linkedNote = ` + ${linked.length} linked FY repayment summar${linked.length === 1 ? 'y' : 'ies'}`;
      }
    }
    list.splice(idx, 1);
    const auditEvent = recordAudit
      ? makeAudit(cfg.opDelete, auditSheetName(cfg.key, target), target.id, `Deleted ${summarizeEntry(cfg.key, target)}`, `Removed entry ${target.id}${linkedNote}`)
      : null;
    if (auditEvent) work.auditLog.push(auditEvent);
    return { applied: true, removedTargets, auditEvent };
  }

  // ----- update ------------------------------------------------------------
  if (op.kind === 'update') {
    const cfg = LEDGER_CONFIG[op.ledger];
    if (!cfg) return { applied: false, reason: 'unknown-ledger' };
    const targetId = String(op.targetId ?? op.entryId ?? (op.entry && op.entry.id) ?? '').trim();
    const list = work[cfg.key];
    const idx = targetId ? list.findIndex(e => e.id === targetId) : -1;
    if (idx < 0) return { applied: false, reason: 'not-found' };
    const previous = list[idx];
    const rawEntry = op.entry && typeof op.entry === 'object' ? op.entry : {};
    const entry = normalizeEntry(op.ledger, { ...previous, ...rawEntry, id: previous.id });
    entry.id = previous.id;
    entry.updatedBy = stampBy;
    entry.updatedAt = at;
    list[idx] = entry;
    const updateLabel = cfg.opUpdate || `Update ${cfg.singular}`;
    const auditEvent = recordAudit
      ? makeAudit(updateLabel, auditSheetName(cfg.key, entry), entry.id, `Updated ${summarizeEntry(cfg.key, entry)}`, `Entry ID: ${entry.id}`)
      : null;
    if (auditEvent) work.auditLog.push(auditEvent);
    return { applied: true, entry, previous, auditEvent };
  }

  // ----- setLists ----------------------------------------------------------
  if (op.kind === 'setLists') {
    const next = normalizeLists(op.lists, work.lists);
    work.lists = next;
    const auditEvent = recordAudit
      ? makeAudit('Update Lists', 'Categories & Lists', '', 'Updated dropdown lists (Categories & Lists)', listCountsSummary(next))
      : null;
    if (auditEvent) work.auditLog.push(auditEvent);
    return { applied: true, lists: next, auditEvent };
  }

  // ----- import ------------------------------------------------------------
  if (op.kind === 'import') {
    const data = op.data && typeof op.data === 'object' ? op.data : {};
    const counts = {};
    const appliedLedgers = [];
    for (const ledger of LEDGER_KEYS) {
      if (!Array.isArray(data[ledger])) continue;
      const cfg = LEDGER_CONFIG[ledger];
      const seen = new Set();
      work[ledger] = data[ledger].map((rawEntry, i) => {
        const entry = normalizeEntry(ledger, rawEntry);
        if (!entry.id || seen.has(entry.id)) entry.id = makeId(cfg.idPrefix);
        seen.add(entry.id);
        entry.updatedBy = String((rawEntry && rawEntry.updatedBy) ?? '') || stampBy;
        entry.updatedAt = toIsoTimestamp(rawEntry && rawEntry.updatedAt) || at;
        return entry;
      });
      counts[ledger] = work[ledger].length;
      appliedLedgers.push(ledger);
    }
    let listsUpdated = false;
    if (data.lists && typeof data.lists === 'object') {
      work.lists = normalizeLists(data.lists, work.lists);
      listsUpdated = true;
    }
    if (!appliedLedgers.length && !listsUpdated) return { applied: false, reason: 'empty-import' };
    const summary = dataCountsSummary(data);
    const auditEvent = recordAudit
      ? makeAudit('Import Workbook', 'Workbook', '', `Imported workbook data (${summary})`, summary)
      : null;
    if (auditEvent) work.auditLog.push(auditEvent);
    return { applied: true, counts, listsUpdated, auditEvent };
  }

  return { applied: false, reason: 'unknown-kind' };
}

// ---------- Access Log helpers ----------------------------------------------
export function newSessionId() {
  let rand = '';
  try {
    if (globalThis.crypto && typeof globalThis.crypto.randomUUID === 'function') {
      rand = globalThis.crypto.randomUUID().replace(/-/g, '').slice(0, 20);
    }
  } catch { /* ignore */ }
  if (!rand) rand = (Date.now().toString(36) + Math.random().toString(36).slice(2, 12)).slice(0, 20);
  return `sess_${rand}`;
}

export function cleanSessionId(raw) {
  const id = String(raw == null ? '' : raw).trim();
  return /^[A-Za-z0-9_-]{6,80}$/.test(id) ? id : newSessionId();
}

export function findAccessSession(work, sessionId) {
  if (!work || !Array.isArray(work.accessLog)) return null;
  return work.accessLog.find(s => s && s.sessionId === sessionId) || null;
}

// Upserts the caller's session. Existing Active rows for the same session are
// refreshed; rows owned by another email or already Ended are reported so the
// caller can rotate to a fresh session id.
export function ensureAccessSession(work, { sessionId, user, email, now = new Date().toISOString() }) {
  if (!Array.isArray(work.accessLog)) work.accessLog = [];
  const nowIso = toIsoTimestamp(now) || new Date().toISOString();
  const sid = cleanSessionId(sessionId);
  const targetEmail = String(email || '').trim().toLowerCase();
  const existing = findAccessSession(work, sid);
  if (!existing) {
    const row = normalizeAccessRow({
      sessionId: sid, user: user || (email ? String(email).split('@')[0] : 'Unknown'), email,
      loginAt: nowIso, lastSeenAt: nowIso, timeSpent: '0s', timeSpentMinutes: 0, status: 'Active'
    });
    work.accessLog.push(row);
    return { ok: true, created: true, sessionId: sid, row };
  }
  const ownerEmail = String(existing.email || '').trim().toLowerCase();
  if (ownerEmail && targetEmail && ownerEmail !== targetEmail) {
    return { ok: false, reason: 'owned-by-other', sessionId: sid };
  }
  if (String(existing.status).toLowerCase() === 'ended') {
    return { ok: false, reason: 'ended', sessionId: sid };
  }
  const elapsed = minutesBetween(existing.loginAt || nowIso, nowIso);
  existing.user = user || existing.user;
  existing.lastSeenAt = nowIso;
  existing.timeSpent = elapsed.timeSpent;
  existing.timeSpentMinutes = elapsed.minutes;
  existing.status = 'Active';
  return { ok: true, created: false, touched: true, sessionId: sid, row: existing };
}

// Ends a session. Used for pagehide finalizes, disconnect and tests.
export function finalizeAccessSession(work, { sessionId, endedAt = new Date().toISOString(), email = '' }) {
  if (!work || !Array.isArray(work.accessLog)) return { ok: false, reason: 'missing' };
  const id = String(sessionId || '').trim();
  const row = work.accessLog.find(s => s && s.sessionId === id);
  if (!row) return { ok: false, reason: 'missing' };
  const targetEmail = String(email || '').trim().toLowerCase();
  const rowEmail = String(row.email || '').trim().toLowerCase();
  if (targetEmail && rowEmail && targetEmail !== rowEmail) return { ok: false, reason: 'forbidden' };
  if (String(row.status).toLowerCase() === 'ended') return { ok: true, already: true, row };
  const endIso = toIsoTimestamp(endedAt) || new Date().toISOString();
  const startMs = Date.parse(row.loginAt || endIso);
  const endMs = Date.parse(endIso);
  const effectiveEnd = Number.isFinite(startMs) && endMs < startMs ? row.loginAt : endIso;
  const elapsed = minutesBetween(row.loginAt || endIso, effectiveEnd);
  row.lastSeenAt = effectiveEnd;
  row.timeSpent = elapsed.timeSpent;
  row.timeSpentMinutes = elapsed.minutes;
  row.status = 'Ended';
  return { ok: true, row, changed: true };
}

// Abandoned sessions (tab closed without a clean finalize) are closed at their
// last heartbeat once they have been silent for longer than staleMs.
export function sweepStaleSessions(work, now = new Date().toISOString(), staleMs = STALE_SESSION_MS) {
  if (!work || !Array.isArray(work.accessLog)) return 0;
  const nowMs = Date.parse(toIsoTimestamp(now) || new Date().toISOString());
  let ended = 0;
  for (const row of work.accessLog) {
    if (!row || String(row.status).toLowerCase() !== 'active') continue;
    const lastMs = Date.parse(row.lastSeenAt || row.loginAt || '');
    if (!Number.isFinite(lastMs)) continue;
    if (nowMs - lastMs > staleMs) {
      const endedAt = row.lastSeenAt || row.loginAt;
      const res = finalizeAccessSession(work, { sessionId: row.sessionId, endedAt });
      if (res.changed) ended++;
    }
  }
  return ended;
}

// Re-export for convenience in UI code.
export { formatDuration };
