// ---------------------------------------------------------------------------
// Dheeraj & Lasya Wealth Tracker (CorpusIQ) v2 — browser application.
//
// Architecture
//   • The Excel workbook data/wealth-tracker.xlsx in a GitHub repository is the
//     single source of truth. GitHub REST Contents API (fine-grained PAT with
//     Contents: Read and write) is used for GET + PUT.
//   • Every user action becomes a semantic Op (opId, kind, ledger, payload,
//     actor, at, target). Ops are applied locally straight away, queued in
//     localStorage and replayed onto the freshly pulled workbook before a
//     single PUT. Audit Log Event IDs make replay idempotent.
//   • Conflicts (409 / 422) refetch the latest workbook, replay the queue and
//     retry. Network failures keep the queue for the next sync / reload.
//   • Access Log sessions are upserted on every sync, heartbeated every 5 min
//     and closed on pagehide (queued finalize flushed on next load), disconnect
//     or after 15 min of silence by any other client.
//   • Without GitHub sync the workbook is read from the site itself
//     (data/wealth-tracker.xlsx, with a bundled snapshot fallback) and edits
//     persist in localStorage with download / import support.
//   • Stored workbook cells are AES-GCM encoded (Access Log and Audit Log stay
//     plaintext); the app decrypts on load and Download Excel exports a fully
//     decoded workbook including both log tabs.
// ---------------------------------------------------------------------------

import {
  APP_TITLE, APP_VERSION, DEFAULT_BRANCH, DEFAULT_WORKBOOK_PATH, EXCEL_MIME, REMOTE_RETRY_LIMIT,
  ACCESS_HEARTBEAT_MS, STALE_SESSION_MS, STORAGE_KEYS, LEGACY_STORAGE_KEYS, IDENTITY_MODES, LIST_META, LIST_KEYS,
  DEFAULT_LISTS, DEFAULT_LIABILITY_SEED, EXPENSE_PAYMENT_MODES, LOAN_PAYMENT_MODES, INVESTMENT_TYPES,
  LIABILITY_TYPES, SETUP_GUIDE_STEPS, identifyAccessKey,
  detectPagesRepo, parseRepoInput, normalizeBranch, normalizeWorkbookPath,
  makeRepoKey, workbookHtmlUrl, resolveActor, inferIdentity, actorLabel, KNOWN_IDENTITIES
} from './config.js';
import {
  formatINR, formatINR2, formatMoney, escapeHtml, makeId, localDateStr, localMonthStr, getMonthKey,
  formatMonthLabel, normalizeFY, parseFYInput, formatFY, currentFY, fyForDate, formatDateTime, formatUpdatedAt,
  formatDuration, minutesBetween, isDheeraj, isLasya, computeMarriageSettlement, investmentPhase,
  parseStockMeta, parseFundMeta, parseFundSpec, formatQty, isPortfolioRow, portfolioGroupKey, portfolioLabel,
  portfolioCategoryLabel, loanDirectionLabel, loanForPayment,
  computeLoanTotals, computeLiabilityTotals, computeLiabilityFyTotals, groupSum, computeOverview, round2,
  paymentBelongsToLoan, paymentBelongsToLiability, STOCK_PORTFOLIO_CATEGORY,
  parseSavingsSpec, parseGoalSpec, formatGoalSpec, parseProjEntry, formatProjMonth, computeFirePlan, requiredMonthlySip, formatINRCr,
  simulateCorpusIq, simulateCorpusIqPlan, solveCorpusIqSip, solveCorpusIqPlanSip, corpusIqMfCagr, DEFAULT_CORPUSIQ_MF_CATEGORIES,
  CORPUSIQ_ALLOCATION_PRESETS, corpusIqMfPresetCategories, corpusIqRiskTierForHorizon
} from './utils.js';
import {
  LEDGER_CONFIG, LEDGER_KEYS, normalizeLists, normalizeEntry, hydrateWork, createInitialWork, parsedToWork,
  buildImportData, applyOperation, summarizeEntry, newSessionId, ensureAccessSession, finalizeAccessSession, sweepStaleSessions
} from './mutations.js';
import { buildWorkbookBuffer, parseWorkbook, InvalidWorkbookError } from './workbook.js';
import {
  GitHubClient, GitHubError, isConflictError, isNotFoundError, friendlyGitHubError, bytesToBase64, base64ToBytes
} from './github.js';

// ---------- Tiny DOM helpers -------------------------------------------------
const $ = (id) => document.getElementById(id);
const EXCELJS = () => globalThis.ExcelJS;
const LOCAL_ACTOR = Object.freeze({ name: 'Local', email: '', login: '', mode: 'local' });
const EXTRA_KEYS = { syncMeta: 'wt2_sync_meta_v1', user: 'wt2_user_v1' };
const MAX_SYNC_LOG_OPS = 30;

// UI type used in rendered delete buttons -> internal ledger key.
const UI_TYPE_TO_LEDGER = {
  income: 'income',
  expense: 'expenses',
  marriage: 'marriageExpenses',
  investment: 'investments',
  loan: 'loans',
  loanPayment: 'loanPayments',
  liability: 'liabilities',
  liabilityPayment: 'liabilityPayments',
  futurePlan: 'futurePlans',
  wealthProjection: 'wealthProjection'
};

class UiError extends Error {
  constructor(message) { super(message); this.name = 'UiError'; }
}

// ---------- Storage helpers ---------------------------------------------------
function readJson(key, fallback = null) {
  try {
    const raw = localStorage.getItem(key);
    if (raw == null) return fallback;
    return JSON.parse(raw);
  } catch { return fallback; }
}

function writeJson(key, value) {
  try { localStorage.setItem(key, JSON.stringify(value)); } catch { /* quota / privacy mode */ }
}

function removeKey(key) {
  try { localStorage.removeItem(key); } catch { /* ignore */ }
}

function getStoredToken() {
  try {
    return localStorage.getItem(STORAGE_KEYS.token) || sessionStorage.getItem(STORAGE_KEYS.token) || '';
  } catch { return ''; }
}

function setStoredToken(token, remember) {
  try {
    if (remember) {
      localStorage.setItem(STORAGE_KEYS.token, token);
      sessionStorage.removeItem(STORAGE_KEYS.token);
    } else {
      sessionStorage.setItem(STORAGE_KEYS.token, token);
      localStorage.removeItem(STORAGE_KEYS.token);
    }
  } catch { /* ignore */ }
}

function clearStoredToken() {
  try { localStorage.removeItem(STORAGE_KEYS.token); } catch { /* ignore */ }
  try { sessionStorage.removeItem(STORAGE_KEYS.token); } catch { /* ignore */ }
}

function loadSavedConfig() {
  const saved = readJson(STORAGE_KEYS.config, null);
  const detected = detectPagesRepo();
  const source = saved && typeof saved === 'object' ? saved : {};
  const repo = typeof source.repo === 'string'
    ? source.repo
    : (detected ? detected.full : '');
  const branch = normalizeBranch(source.branch || DEFAULT_BRANCH);
  const path = normalizeWorkbookPath(source.path || DEFAULT_WORKBOOK_PATH);
  const identityMode = IDENTITY_MODES.some(m => m.value === source.identityMode) ? source.identityMode : 'auto';
  return {
    repo,
    branch: branch.ok ? branch.branch : DEFAULT_BRANCH,
    path: path.ok ? path.path : DEFAULT_WORKBOOK_PATH,
    identityMode,
    rememberToken: !!source.rememberToken
  };
}

function saveConfig(next) {
  const clean = {
    repo: String(next.repo || ''),
    branch: String(next.branch || DEFAULT_BRANCH),
    path: String(next.path || DEFAULT_WORKBOOK_PATH),
    identityMode: IDENTITY_MODES.some(m => m.value === next.identityMode) ? next.identityMode : 'auto',
    rememberToken: !!next.rememberToken
  };
  state.config = clean;
  writeJson(STORAGE_KEYS.config, clean);
  return clean;
}

function targetKeyFromConfig(cfg) {
  if (!cfg) return '';
  const parsed = parseRepoInput(cfg.repo);
  const branch = normalizeBranch(cfg.branch);
  const path = normalizeWorkbookPath(cfg.path);
  if (!parsed.ok || !branch.ok || !path.ok) return '';
  return makeRepoKey({ owner: parsed.owner, repo: parsed.repo, branch: branch.branch, path: path.path });
}

function activeConfigParsed() {
  const parsed = parseRepoInput(state.config.repo);
  if (!parsed.ok) return null;
  const branch = normalizeBranch(state.config.branch);
  const path = normalizeWorkbookPath(state.config.path);
  if (!branch.ok || !path.ok) return null;
  return { owner: parsed.owner, repo: parsed.repo, full: parsed.full, branch: branch.branch, path: path.path };
}

function sanitizePendingOps(raw) {
  if (!Array.isArray(raw)) return [];
  return raw.filter(op => op && typeof op === 'object' && op.opId && op.kind);
}

function sanitizeFinalizes(raw) {
  if (!Array.isArray(raw)) return [];
  return raw.filter(f => f && typeof f === 'object' && f.id).map(f => ({
    id: String(f.id), endedAt: String(f.endedAt || new Date().toISOString()),
    email: String(f.email || ''), target: String(f.target || '')
  }));
}

function sanitizeAccessSessions(raw) {
  if (!Array.isArray(raw)) return [];
  return raw.filter(s => s && typeof s === 'object' && s.sessionId && s.loginAt).map(s => ({
    sessionId: String(s.sessionId),
    user: String(s.user || ''),
    email: String(s.email || ''),
    loginAt: String(s.loginAt),
    lastSeenAt: String(s.lastSeenAt || s.loginAt),
    endedAt: s.endedAt ? String(s.endedAt) : '',
    timeSpent: String(s.timeSpent || '0s'),
    timeSpentMinutes: Number(s.timeSpentMinutes) || 0,
    status: String(s.status || 'Ended')
  }));
}

function actorFromGrant(grant) {
  if (!grant) return LOCAL_ACTOR;
  return { name: grant.name, email: '', login: '', mode: 'access-key', detected: grant.name };
}

// ---------- Bootstrapping state -------------------------------------------------
function migrateLegacyLocalData() {
  try {
    if (localStorage.getItem(STORAGE_KEYS.work)) return false;
    if (localStorage.getItem(STORAGE_KEYS.legacyMigrated)) return false;
  } catch { return false; }
  const legacyData = readJson(LEGACY_STORAGE_KEYS.data, null);
  const legacyLists = readJson(LEGACY_STORAGE_KEYS.lists, null);
  try { localStorage.setItem(STORAGE_KEYS.legacyMigrated, '1'); } catch { /* ignore */ }
  if (!legacyData && !legacyLists) return false;
  try {
    const base = createInitialWork();
    let lists = base.lists;
    if (legacyLists && typeof legacyLists === 'object') {
      lists = normalizeLists({ ...base.lists, ...legacyLists }, base.lists);
      let oldListsMigrated = false;
      try { oldListsMigrated = !!localStorage.getItem(LEGACY_STORAGE_KEYS.oldListsMigrated); } catch { /* ignore */ }
      if (!oldListsMigrated) {
        // Same v7 migration as the original tracker: add any newer CorpusIQ
        // categories that are missing from the saved custom list.
        for (const cat of DEFAULT_LISTS.corpusCategories) {
          if (!lists.corpusCategories.includes(cat)) lists.corpusCategories.push(cat);
        }
        try { localStorage.setItem(LEGACY_STORAGE_KEYS.oldListsMigrated, '1'); } catch { /* ignore */ }
      }
    }
    const raw = legacyData && typeof legacyData === 'object' ? { ...legacyData } : {};
    raw.lists = lists;
    if (legacyData && legacyData.lists && typeof legacyData.lists === 'object') {
      raw.lists = normalizeLists({ ...lists, ...legacyData.lists }, lists);
    }
    // Liabilities absent from the legacy snapshot keep the opening liability seed.
    state.work = hydrateWork(raw);
    saveWorkCache();
    return true;
  } catch {
    return false;
  }
}

const initialSavedWork = readJson(STORAGE_KEYS.work, null);
const initialConfig = loadSavedConfig();
const initialToken = getStoredToken();
const initialTarget = initialConfig.repo ? targetKeyFromConfig(initialConfig) : '';
// Access-key grants are intentionally memory-only: every full page load/reload
// starts locked and requires the key again.
const initialGrant = null;

const state = {
  work: initialSavedWork ? hydrateWork(initialSavedWork) : createInitialWork(),
  // Mirrors of state.work kept for rendering (synced by syncStateFromWork).
  lists: {}, income: [], expenses: [], marriageExpenses: [], investments: [],
  loans: [], loanPayments: [], liabilities: [], liabilityPayments: [], futurePlans: [], wealthProjection: [], accessLog: [], auditLog: [],
  charts: {},
  expandedPortfolios: new Set(),
  expandedLoans: new Set(),
  expandedLoanFYs: new Set(),
  config: initialConfig,
  token: initialToken,
  connected: false,
  envManagedGitHub: false,
  runtimeManagedGitHub: false,
  authorized: false,
  accessGrant: initialGrant,
  localSessions: sanitizeAccessSessions(readJson(STORAGE_KEYS.accessSessions, [])),
  targetKey: '',
  user: null,
  actor: initialGrant ? actorFromGrant(initialGrant) : LOCAL_ACTOR,
  sessionId: newSessionId(),
  pendingOps: sanitizePendingOps(readJson(STORAGE_KEYS.pendingOps, [])),
  pendingFinalizes: sanitizeFinalizes(readJson(STORAGE_KEYS.pendingFinalizes, [])),
  pendingDelete: null,
  editingLoanId: null,
  editingLiabilityId: null,
  editingInvestmentId: null,
  editingPlanId: null,
  editingPlanNode: null,
  editingLoanPaymentId: null,
  syncError: '',
  missingWorkbook: false,
  conflictRetrying: false,
  isOnline: true,
  syncing: false,
  lastSyncedAt: '',
  lastHeartbeatAt: 0,
  heartbeatTimer: null,
  localHeartbeatTimer: null,
  localDiskSync: false,
  localDiskSaving: false,
  localDiskSavedAt: '',
  localDiskError: '',
  remoteSha: '',
  syncMeta: readJson(EXTRA_KEYS.syncMeta, {}) || {},
  migrationNotice: false
};

// ---------- State <-> work sync -------------------------------------------------
function syncStateFromWork() {
  const w = state.work;
  state.lists = w.lists;
  for (const ledger of LEDGER_KEYS) state[ledger] = w[ledger];
  state.accessLog = w.accessLog;
  state.auditLog = w.auditLog;
}

function saveWorkCache() {
  writeJson(STORAGE_KEYS.work, state.work);
}

function savePendingOps() {
  writeJson(STORAGE_KEYS.pendingOps, state.pendingOps);
}

function savePendingFinalizes() {
  writeJson(STORAGE_KEYS.pendingFinalizes, state.pendingFinalizes);
}

syncStateFromWork();

// Establish whether a saved token + repo should auto-connect on this page load.
// App access itself is granted only by a valid access-key grant — a stored
// GitHub token alone never unlocks the tracker.
(function initializeConnectionState() {
  state.isOnline = (typeof navigator === 'undefined' || navigator.onLine !== false);
  state.authorized = !!state.accessGrant;
  const target = state.token ? targetKeyFromConfig(state.config) : '';
  if (state.token && target) {
    state.connected = true;
    state.targetKey = target;
    const cachedUser = readJson(EXTRA_KEYS.user, null);
    state.user = cachedUser && cachedUser.login ? cachedUser : null;
    if (!state.accessGrant) state.actor = state.user ? resolveActor(state.user, 'auto') : LOCAL_ACTOR;
    const meta = state.syncMeta && state.syncMeta[target] ? state.syncMeta[target] : null;
    state.lastSyncedAt = meta ? meta.at : '';
  }
})();

// Server-provided GitHub sync (token comes from the gitignored secrets env file
// on the local dev server). Only non-secret metadata is ever sent to the browser.
const serverConfig = { promise: null, data: null };

async function loadServerConfig() {
  if (serverConfig.promise) return serverConfig.promise;
  serverConfig.promise = (async () => {
    try {
      if (typeof location === 'undefined' || !/^https?:$/i.test(location.protocol)) return null;
      const res = await fetch('/api/app-config', { cache: 'no-store' });
      if (!res.ok) return null;
      const data = await res.json();
      if (!data || !data.ok) return null;
      serverConfig.data = data;
      if (data.localSync) state.localDiskSync = true;
      return data;
    } catch {
      return null;
    }
  })();
  return serverConfig.promise;
}

function connectEnvGitHub() {
  const data = serverConfig.data;
  const gh = data && data.github;
  if (!gh || !gh.enabled || !gh.repo) return false;
  const parsed = parseRepoInput(gh.repo);
  const branch = normalizeBranch(gh.branch || DEFAULT_BRANCH);
  const path = normalizeWorkbookPath(gh.path || DEFAULT_WORKBOOK_PATH);
  if (!parsed.ok || !branch.ok || !path.ok) return false;
  state.config = {
    ...state.config,
    repo: parsed.full,
    branch: branch.branch,
    path: path.path
  };
  state.token = 'env-managed';
  state.envManagedGitHub = true;
  state.runtimeManagedGitHub = false;
  state.connected = true;
  state.targetKey = targetKeyFromConfig(state.config);
  const cachedUser = readJson(EXTRA_KEYS.user, null);
  state.user = cachedUser && cachedUser.login ? cachedUser : null;
  if (!state.accessGrant) state.actor = state.user ? resolveActor(state.user, 'auto') : LOCAL_ACTOR;
  const meta = state.syncMeta && state.syncMeta[state.targetKey] ? state.syncMeta[state.targetKey] : null;
  state.lastSyncedAt = meta ? meta.at : '';
  return true;
}

// Static-hosting runtime config (GitHub Pages). The deployment workflow writes
// assets/js/runtime-config.js from repository secrets into the built artifact;
// the source tree only carries a disabled placeholder.
function connectRuntimeGitHub() {
  const cfg = (typeof globalThis !== 'undefined' && globalThis.__WEALTH_TRACKER_RUNTIME_CONFIG__) || null;
  const gh = cfg && cfg.github;
  if (!gh || !gh.enabled || !gh.repo || !gh.token) return false;
  const parsed = parseRepoInput(gh.repo);
  const branch = normalizeBranch(gh.branch || DEFAULT_BRANCH);
  const path = normalizeWorkbookPath(gh.path || DEFAULT_WORKBOOK_PATH);
  if (!parsed.ok || !branch.ok || !path.ok) return false;
  state.config = {
    ...state.config,
    repo: parsed.full,
    branch: branch.branch,
    path: path.path
  };
  state.token = String(gh.token).trim();
  state.envManagedGitHub = false;
  state.runtimeManagedGitHub = true;
  state.connected = true;
  state.targetKey = targetKeyFromConfig(state.config);
  const cachedUser = readJson(EXTRA_KEYS.user, null);
  state.user = cachedUser && cachedUser.login ? cachedUser : null;
  if (!state.accessGrant) state.actor = state.user ? resolveActor(state.user, 'auto') : LOCAL_ACTOR;
  const meta = state.syncMeta && state.syncMeta[state.targetKey] ? state.syncMeta[state.targetKey] : null;
  state.lastSyncedAt = meta ? meta.at : '';
  return true;
}

async function loadServerConfigAndConnect() {
  // Build-time runtime config is only enabled in the deployed static artifact
  // (the checked-in placeholder is disabled). Use it directly so static hosting
  // never probes/404s /api/app-config and connects immediately after unlock.
  if (connectRuntimeGitHub()) return true;
  await loadServerConfig();
  return connectEnvGitHub();
}

// ---------- Toasts & banners -----------------------------------------------------
const toastState = { lastKey: '', lastAt: 0 };

function showToastOnce(message, type = 'info', key = '', windowMs = 15000) {
  const now = Date.now();
  if (key && toastState.lastKey === key && now - toastState.lastAt < windowMs) return;
  if (key) { toastState.lastKey = key; toastState.lastAt = now; }
  showToast(message, type);
}

function showToast(message, type = 'info') {
  const container = $('toast-container');
  if (!container) return;
  const styles = {
    success: 'bg-emerald-600 text-white border-emerald-700',
    error: 'bg-rose-600 text-white border-rose-700',
    warning: 'bg-amber-500 text-white border-amber-600',
    info: 'bg-slate-900 text-white border-slate-800'
  };
  const el = document.createElement('div');
  el.className = `pointer-events-auto flex items-start gap-2.5 rounded-xl border px-4 py-3 text-xs font-medium shadow-lg ${styles[type] || styles.info}`;
  el.setAttribute('role', type === 'error' ? 'alert' : 'status');
  const icon = type === 'success' ? '✓' : type === 'error' ? '!' : type === 'warning' ? '⚠' : 'ℹ';
  el.innerHTML = `<span class="shrink-0 font-bold" aria-hidden="true">${icon}</span><span class="leading-relaxed break-words">${escapeHtml(message)}</span>`;
  container.appendChild(el);
  setTimeout(() => {
    el.style.transition = 'opacity 0.25s ease';
    el.style.opacity = '0';
    setTimeout(() => el.remove(), 260);
  }, type === 'error' ? 6500 : 4200);
}

// ---------- Sync engine ---------------------------------------------------------
const delay = (ms) => new Promise(resolve => setTimeout(resolve, ms));
let syncPromise = null;
let syncPendingFlag = false;
let syncNextReason = 'manual';
let syncNextQuiet = false;

function makeClient() {
  if (state.envManagedGitHub) {
    const origin = (typeof location !== 'undefined' && /^https?:$/i.test(location.protocol))
      ? location.origin
      : 'http://127.0.0.1:4173';
    return new GitHubClient({ token: 'env-managed', apiBase: `${origin}/api/github` });
  }
  if (!state.token) throw new GitHubError('Not connected to GitHub. Open GitHub Setup to connect.', { status: 0, code: 'NO_TOKEN' });
  return new GitHubClient({ token: state.token });
}

function persistUserCache(user) {
  if (user && user.login) writeJson(EXTRA_KEYS.user, user);
}

function setGateStatus(message, tone = 'info') {
  const el = $('auth-gate-status');
  if (!el) return;
  if (!message) {
    el.textContent = '';
    el.className = 'hidden rounded-xl px-3.5 py-2.5 text-xs font-medium leading-relaxed';
    return;
  }
  const tones = {
    info: 'bg-slate-50 text-slate-700 border border-slate-200',
    success: 'bg-emerald-50 text-emerald-800 border border-emerald-200',
    warning: 'bg-amber-50 text-amber-900 border border-amber-200',
    error: 'bg-rose-50 text-rose-800 border border-rose-200'
  };
  el.textContent = message;
  el.className = `rounded-xl px-3.5 py-2.5 text-xs font-medium leading-relaxed ${tones[tone] || tones.info}`;
}

function isAdmin() {
  return !!(state.accessGrant && state.accessGrant.admin);
}

function updateAuthGateUI() {
  const gate = $('auth-gate');
  const header = $('app-header');
  const main = $('app-main');
  const allowed = !!state.authorized;
  if (gate) gate.classList.toggle('hidden', allowed);
  if (header) header.classList.toggle('hidden', !allowed);
  if (main) main.classList.toggle('hidden', !allowed);
  // Audit Log & Access Log tabs are admin-key only.
  document.querySelectorAll('.nav-tab[data-admin]').forEach(btn => btn.classList.toggle('hidden', !isAdmin()));
}

async function verifyAuthorizedUser(client) {
  // No email address check: anyone who can present a working GitHub token with
  // access to the configured repository is allowed to sync. App access itself
  // is controlled solely by the access-key gate.
  const user = await client.getUser();
  if (!user || !String(user.login || '').trim()) {
    throw new UiError('GitHub did not return an authenticated account for this token. Check that the token is valid and has repository access.');
  }
  const login = String(user.login || '').trim();
  const verifiedUser = {
    login,
    name: String(user.name || '').trim(),
    email: '',
    avatarUrl: String(user.avatarUrl || '')
  };
  const actor = {
    name: verifiedUser.name || login,
    email: '',
    login,
    mode: 'github',
    detected: null
  };
  return { user: verifiedUser, actor };
}

function lockOutUnauthorized(message) {
  state.connected = false;
  state.envManagedGitHub = false;
  state.runtimeManagedGitHub = false;
  state.token = '';
  state.user = null;
  state.targetKey = '';
  state.remoteSha = '';
  state.syncError = '';
  state.missingWorkbook = false;
  clearStoredToken();
  removeKey(EXTRA_KEYS.user);
  stopHeartbeat();
  if (state.accessGrant) {
    // Access-key users stay inside the app — only the GitHub sync is dropped.
    state.authorized = true;
    state.actor = actorFromGrant(state.accessGrant);
    updateAuthGateUI();
    updateConnectionUI();
    updateWorkbookInfo();
    showToast(message, 'error');
    // Fall back to the repo's own workbook so data still displays.
    tryAutoLoadSiteWorkbook({ quiet: true });
    return;
  }
  state.authorized = false;
  state.actor = LOCAL_ACTOR;
  state.work = createInitialWork();
  syncStateFromWork();
  removeKey(STORAGE_KEYS.work);
  stopLocalHeartbeat();
  setGateStatus(message, 'error');
  updateAuthGateUI();
}

async function ensureUserLoaded(client) {
  if (state.user && state.user.login) {
    return state.user;
  }
  const { user, actor } = await verifyAuthorizedUser(client);
  state.user = user;
  persistUserCache(user);
  // GitHub verification only validates the sync token — the access-key grant
  // decides who is signed in, so entries keep the key holder's identity.
  if (!state.accessGrant) state.actor = actor;
  return user;
}

function persistSyncMeta(target, { sha, htmlUrl, at }) {
  const stamp = at || new Date().toISOString();
  const meta = { ...(state.syncMeta || {}) };
  meta[target] = { sha: sha || '', htmlUrl: htmlUrl || '', at: stamp };
  state.syncMeta = meta;
  writeJson(EXTRA_KEYS.syncMeta, meta);
  state.lastSyncedAt = stamp;
}

function pendingOpsForCurrentTarget() {
  if (!state.connected || !state.targetKey) return [];
  return state.pendingOps.filter(op => op.target === state.targetKey);
}

function markMissingWorkbook(cfg, err, quiet) {
  state.missingWorkbook = true;
  state.syncError = '';
  if (!quiet) {
    showToastOnce(
      `Workbook not found at ${cfg.full}@${cfg.branch}:${cfg.path}. Use "Create workbook in repo" in GitHub Setup — nothing was overwritten.`,
      'warning', 'missing-workbook', 12000
    );
  }
  updateConnectionUI();
  updateWorkbookInfo();
  return { ok: false, missing: true, error: err, message: `Workbook not found at ${cfg.path} in ${cfg.full}@${cfg.branch}.` };
}

function markSyncError(err, quiet) {
  let message;
  if (err && err.code === 'INVALID_WORKBOOK') message = err.message;
  else if (err instanceof UiError) message = err.message;
  else message = friendlyGitHubError(err);
  state.syncError = message;
  if (!quiet) showToastOnce(message, 'error', `sync-error:${message}`, 12000);
  updateConnectionUI();
  updateWorkbookInfo();
  return { ok: false, error: err, message };
}

function shortEntry(ledger, e = {}) {
  switch (ledger) {
    case 'income': return `"${e.description || 'Income'}" ${formatINR(e.amount)} (${e.owner || '—'})`;
    case 'expenses': return `"${e.item || 'Expense'}" ${formatINR(e.amount)} (${e.category || '—'}, ${e.owner || '—'})`;
    case 'marriageExpenses': return `"${e.description || e.type || 'Marriage expense'}" ${formatINR(e.amount)} (${e.paidBy || '—'})`;
    case 'investments': return `"${e.asset || 'Investment'}" ${formatINR(e.invested)} → ${formatINR(e.current)}`;
    case 'loans': return `"${e.name || 'Loan'}" ${formatINR(e.principal)} (${loanDirectionLabel(e.direction)})`;
    case 'loanPayments': return `${formatINR(e.amount)} on "${e.loanName || 'loan'}"`;
    case 'liabilities': return `"${e.name || 'Liability'}" ${formatINR(e.outstanding)}`;
    case 'liabilityPayments': return `${formatFY(e.fy)} "${e.liabilityName || 'liability'}"`;
    case 'futurePlans': return `"${e.name || 'Plan'}" budget ${formatINR(e.budget)} • saved ${formatINR(e.saved)}`;
    default: return 'entry';
  }
}

function describeOpForCommit(op, res) {
  const cfg = LEDGER_CONFIG[op.ledger];
  if (op.kind === 'add') return `${(cfg && cfg.opAdd) || 'Add entry'} — ${shortEntry(op.ledger, (res && res.entry) || op.entry || {})}`;
  if (op.kind === 'delete') {
    const target = (res && res.removedTargets && res.removedTargets[0]) || op.entry || { id: op.targetId };
    const label = cfg ? `${cfg.opDelete} — ${shortEntry(op.ledger, target)}` : 'Delete entry';
    const extra = res && res.removedTargets && res.removedTargets.length > 1 ? ` (+${res.removedTargets.length - 1} linked)` : '';
    return label + extra;
  }
  if (op.kind === 'update') {
    const label = cfg && cfg.opUpdate ? cfg.opUpdate : 'Update entry';
    return `${label} — ${shortEntry(op.ledger, (res && res.entry) || op.entry || {})}`;
  }
  if (op.kind === 'setLists') return 'Update Lists (Categories & Lists)';
  if (op.kind === 'import') {
    const counts = (res && res.counts) || {};
    const parts = LEDGER_KEYS.filter(k => counts[k] !== undefined).map(k => `${LEDGER_CONFIG[k].title}: ${counts[k]}`);
    if (res && res.listsUpdated) parts.push('Lists');
    return `Import Workbook (${parts.join(', ') || 'data'})`;
  }
  return 'Update workbook';
}

function buildCommitMessage({ appliedResults, finalizeDirty, sessionCreated, reason }) {
  const who = state.actor.name || state.actor.login || 'User';
  const applied = (appliedResults || []).filter(item => item && item.res && item.res.applied);
  if (applied.length) {
    const parts = applied.map(item => describeOpForCommit(item.op, item.res));
    const head = parts.slice(0, 3).join('; ');
    const extra = parts.length > 3 ? ` (+${parts.length - 3} more)` : '';
    return `${who}: ${head}${extra}`.slice(0, 240);
  }
  if (finalizeDirty) return `${who}: Close access session — ${APP_TITLE}`;
  if (sessionCreated) return `${who}: Start access session — ${APP_TITLE}`;
  if (reason === 'heartbeat') return `${who}: Access heartbeat — ${APP_TITLE}`;
  return `${who}: Sync workbook — ${APP_TITLE}`;
}

/**
 * One pull → replay → commit attempt loop (with conflict retry).
 * Pending operations and finalizes are only removed from localStorage after a
 * successful PUT (or when the remote already reflects the desired state).
 */
async function runSyncOnce(reason, quiet) {
  if (!state.connected || !state.authorized) return { ok: true, skipped: true };
  const cfg = activeConfigParsed();
  const target = state.targetKey;
  if (!cfg || !state.token || !target) return { ok: true, skipped: true };

  state.syncing = true;
  state.isOnline = (typeof navigator === 'undefined' || navigator.onLine !== false);
  updateConnectionUI();

  let client;
  try {
    client = makeClient();
    await ensureUserLoaded(client);
  } catch (err) {
    state.syncing = false;
    if (err instanceof UiError || (err && (err.status === 401 || err.code === 'AUTH'))) {
      const msg = err instanceof UiError ? err.message : friendlyGitHubError(err);
      lockOutUnauthorized(msg);
      return { ok: false, unauthorized: true, error: err, message: msg };
    }
    return markSyncError(err, quiet);
  }

  try {
    for (let attempt = 0; attempt <= REMOTE_RETRY_LIMIT; attempt++) {
      let file;
      try {
        file = await client.getFile(cfg.owner, cfg.repo, cfg.path, cfg.branch);
      } catch (err) {
        if (isNotFoundError(err)) return markMissingWorkbook(cfg, err, quiet);
        throw err;
      }

      let parsed;
      try {
        parsed = await parseWorkbook(EXCELJS(), file.bytes);
      } catch (err) {
        const message = err instanceof InvalidWorkbookError
          ? `The file at ${cfg.path} is not a valid tracker workbook: ${err.message}`
          : `The file at ${cfg.path} could not be read as an .xlsx workbook.`;
        const wrapped = new Error(message);
        wrapped.code = 'INVALID_WORKBOOK';
        wrapped.cause = err;
        throw wrapped;
      }

      const remoteWork = parsedToWork(parsed, createInitialWork());
      const nowIso = new Date().toISOString();

      // 1) Finalize sessions queued by pagehide / earlier failed disconnects.
      const finals = state.pendingFinalizes.filter(f => f.target === target);
      const resolvedFinalizeIds = new Set();
      let finalizeDirty = false;
      for (const f of finals) {
        const res = finalizeAccessSession(remoteWork, { sessionId: f.id, endedAt: f.endedAt, email: f.email });
        resolvedFinalizeIds.add(f.id);
        if (res && res.changed) finalizeDirty = true;
      }

      // 2) Close abandoned sessions from other tabs/devices (> 15 minutes silent).
      const swept = sweepStaleSessions(remoteWork, nowIso);

      // 3) Replay queued operations for this repo target. Every snapshot op is
      //    resolved: applied, already present (duplicate id/event) or moot
      //    (deleting something already gone). Nothing stays stuck forever.
      const opsSnapshot = state.pendingOps.filter(op => op.target === target);
      const appliedResults = [];
      for (const op of opsSnapshot) {
        let res;
        try { res = applyOperation(remoteWork, op, { now: op.at }); }
        catch (err) { res = { applied: false, reason: 'invalid-op' }; }
        appliedResults.push({ op, res });
      }

      // 4) Upsert this tab's Access Log row. If our row ended / belongs to a
      //    different email (for example after a stale sweep), rotate the id.
      let sessionRes = ensureAccessSession(remoteWork, {
        sessionId: state.sessionId, user: state.actor.name, email: state.actor.email, now: nowIso
      });
      if (!sessionRes || !sessionRes.ok) {
        state.sessionId = newSessionId();
        sessionRes = ensureAccessSession(remoteWork, {
          sessionId: state.sessionId, user: state.actor.name, email: state.actor.email, now: nowIso
        });
      }

      const buffer = await buildWorkbookBuffer(EXCELJS(), remoteWork, { generatedAt: nowIso });
      const contentBase64 = bytesToBase64(buffer);
      const message = buildCommitMessage({
        appliedResults, finalizeDirty, sessionCreated: !!(sessionRes && sessionRes.created), reason
      });

      let putRes;
      try {
        putRes = await client.putFile(cfg.owner, cfg.repo, cfg.path, {
          contentBase64, message, sha: file.sha, branch: cfg.branch
        });
      } catch (err) {
        if (isConflictError(err) && attempt < REMOTE_RETRY_LIMIT) {
          // Someone else committed meanwhile: refetch latest, replay queue, retry.
          state.conflictRetrying = true;
          updateConnectionUI();
          await delay(250 * (attempt + 1));
          continue;
        }
        throw err;
      }

      // 5) Commit succeeded — clear only what was included in this PUT.
      state.pendingFinalizes = state.pendingFinalizes.filter(f => !(f.target === target && resolvedFinalizeIds.has(f.id)));
      const resolvedOpIds = new Set(opsSnapshot.map(op => op.opId));
      state.pendingOps = state.pendingOps.filter(op => !(op.target === target && resolvedOpIds.has(op.opId)));
      savePendingFinalizes();
      savePendingOps();

      // Keep any ops that arrived while the PUT was in flight visible locally.
      for (const op of state.pendingOps) {
        if (op.target !== target) continue;
        try { applyOperation(remoteWork, op, { now: op.at }); } catch { /* ignore */ }
      }

      state.work = hydrateWork(remoteWork);
      state.remoteSha = putRes.sha || '';
      state.missingWorkbook = false;
      state.syncError = '';
      state.conflictRetrying = false;
      state.isOnline = true;
      state.lastHeartbeatAt = Date.now();
      state.sessionId = sessionRes.sessionId || state.sessionId;
      persistSyncMeta(target, { sha: putRes.sha || '', htmlUrl: putRes.htmlUrl || file.htmlUrl, at: new Date().toISOString() });
      syncStateFromWork();
      saveWorkCache();
      state.syncing = false;
      refreshAll();

      return {
        ok: true,
        applied: appliedResults.filter(item => item.res && item.res.applied).length,
        attempts: attempt + 1,
        session: sessionRes,
        finalizeDirty,
        swept
      };
    }
    throw new GitHubError('Could not save the workbook after several conflict retries.', { status: 409, code: 'CONFLICT' });
  } catch (err) {
    state.syncing = false;
    state.conflictRetrying = false;
    const result = markSyncError(err, quiet);
    return result;
  }
}

/** Serialized sync queue: overlapping requests collapse into a follow-up run. */
function requestSync(reason = 'manual', { quiet = false } = {}) {
  if (!state.connected) return Promise.resolve({ ok: true, skipped: true });
  syncPendingFlag = true;
  syncNextReason = reason;
  syncNextQuiet = quiet;
  if (syncPromise) {
    if (!quiet) syncNextQuiet = false;
    return syncPromise;
  }
  syncPromise = (async () => {
    let last = { ok: true };
    while (syncPendingFlag) {
      syncPendingFlag = false;
      const runReason = syncNextReason;
      const runQuiet = syncNextQuiet;
      last = await runSyncOnce(runReason, runQuiet);
    }
    return last;
  })().finally(() => {
    syncPromise = null;
    syncPendingFlag = false;
    state.syncing = false;
    updateConnectionUI();
  });
  return syncPromise;
}

async function handleSyncNow() {
  if (!state.connected) { openSetupModal(); return; }
  const btn = $('btn-sync-now');
  if (!btn || btn.disabled) return;
  btn.disabled = true;
  try {
    const res = await requestSync('manual', { quiet: false });
    if (res && res.ok) {
      const queued = res.applied || 0;
      showToast(queued > 0
        ? `Synced with GitHub — ${queued} queued change${queued === 1 ? '' : 's'} saved.`
        : 'Synced with GitHub — workbook is up to date.', 'success');
      refreshAll();
    }
  } finally {
    if (btn) btn.disabled = false;
  }
}

// ---------- Same-site workbook auto-load --------------------------------------
// The site is served from the same repository that stores
// There is a single mode: once unlocked, the Excel workbook in data/ is the
// source of truth. The workbook is fetched from the site itself (no GitHub
// credentials needed for reads), with a bundled snapshot as fallback so it
// also works on file://. If no readable workbook exists the tracker is empty.
let siteWorkbookTried = false;
let localSaveTimer = null;
let localSavePromise = null;
let localSaveDirty = false;

async function detectLocalDiskSync() {
  if (state.localDiskSync) return true;
  if (state.connected) return false;
  const cfg = await loadServerConfig();
  if (cfg && cfg.localSync) {
    state.localDiskSync = true;
    return true;
  }
  return false;
}

function scheduleLocalDiskSave() {
  if (state.connected || !state.localDiskSync || !state.authorized) return;
  localSaveDirty = true;
  if (localSaveTimer) clearTimeout(localSaveTimer);
  localSaveTimer = setTimeout(() => { localSaveTimer = null; flushLocalDiskSave(); }, 250);
}

async function flushLocalDiskSave() {
  if (state.connected || !state.localDiskSync || !state.authorized) return false;
  if (localSavePromise) {
    localSaveDirty = true;
    return localSavePromise;
  }
  localSaveDirty = false;
  state.localDiskSaving = true;
  state.localDiskError = '';
  updateConnectionUI();
  updateWorkbookInfo();
  localSavePromise = (async () => {
    let ok = false;
    try {
      const buffer = await buildWorkbookBuffer(EXCELJS(), hydrateWork(state.work), { generatedAt: new Date().toISOString() });
      const res = await fetch('/api/local-workbook', {
        method: 'PUT',
        headers: { 'Content-Type': EXCEL_MIME },
        body: buffer,
        cache: 'no-store'
      });
      if (!res.ok) {
        let message = `Server responded ${res.status}`;
        try { const data = await res.json(); if (data && data.error) message = data.error; } catch { /* ignore */ }
        throw new Error(message);
      }
      state.localDiskSavedAt = new Date().toISOString();
      state.localDiskError = '';
      ok = true;
    } catch (err) {
      state.localDiskError = (err && err.message) || 'Could not write data/wealth-tracker.xlsx.';
      showToastOnce(`Could not save data/wealth-tracker.xlsx: ${state.localDiskError}`, 'error', 'local-disk-save-error', 12000);
    } finally {
      state.localDiskSaving = false;
      localSavePromise = null;
      updateConnectionUI();
      updateWorkbookInfo();
      if (localSaveDirty && !state.localDiskError) scheduleLocalDiskSave();
    }
    return ok;
  })();
  return localSavePromise;
}

function applyWorkbookWork(remoteWork) {
  // Preserve browser-local edits made before the workbook on disk/GitHub
  // contained them (for example when the local file write failed or the app
  // is running on static hosting without GitHub sync).
  if (!state.connected && hasUnsyncedLocalEdits(remoteWork)) {
    state.work = hydrateWork(state.work);
    reapplyPendingToWork(state.work, '');
    syncStateFromWork();
    saveWorkCache();
    refreshAll();
    if (state.localDiskSync) scheduleLocalDiskSave();
    return;
  }
  state.work = hydrateWork(remoteWork);
  reapplyPendingToWork(state.work, '');
  syncStateFromWork();
  saveWorkCache();
  refreshAll();
}

async function tryAutoLoadSiteWorkbook({ quiet = false } = {}) {
  if (siteWorkbookTried || state.connected || !state.authorized) return false;
  siteWorkbookTried = true;
  await detectLocalDiskSync();
  const cfgPath = state.config.path || DEFAULT_WORKBOOK_PATH;
  const candidates = [cfgPath, DEFAULT_WORKBOOK_PATH].filter((p, i, a) => p && a.indexOf(p) === i);
  for (const p of candidates) {
    try {
      const res = await fetch(p, { cache: 'no-store' });
      if (!res.ok) continue;
      const buf = await res.arrayBuffer();
      const parsed = await parseWorkbook(EXCELJS(), buf);
      if (state.connected) return false;
      applyWorkbookWork(parsedToWork(parsed, createInitialWork()));
      if (!quiet) showToast(`Loaded ${p}.`, 'info');
      return true;
    } catch (err) {
      /* try the next candidate path */
    }
  }
  // Fallback: bundled snapshot of data/wealth-tracker.xlsx (works on file://).
  let loaded = false;
  try {
    const b64 = globalThis.__WORKBOOK_BUNDLE_B64;
    if (b64 && !state.connected) {
      const parsed = await parseWorkbook(EXCELJS(), base64ToBytes(b64));
      applyWorkbookWork(parsedToWork(parsed, createInitialWork()));
      if (!quiet) showToast(`Loaded ${globalThis.__WORKBOOK_BUNDLE_PATH || DEFAULT_WORKBOOK_PATH}.`, 'info');
      loaded = true;
    }
  } catch (err) {
    /* fall through to empty state */
  }
  // No readable workbook anywhere — the tracker is empty.
  if (!loaded && !state.connected) {
    state.work = hydrateWork(createInitialWork());
    syncStateFromWork();
    saveWorkCache();
    refreshAll();
    if (!quiet) showToast('Workbook not found — tracker is empty.', 'warning');
  }
  return loaded;
}

// ---------- Applying operations --------------------------------------------------
function createOp(kind, payload = {}) {
  return {
    opId: makeId('op'),
    kind,
    ...payload,
    actor: {
      name: state.actor.name || 'Local',
      email: state.actor.email || '',
      login: state.actor.login || ''
    },
    at: new Date().toISOString(),
    target: state.connected ? state.targetKey : ''
  };
}

/**
 * Applies an Op to local state straight away, queues it when connected and
 * kicks off the serialized sync. Returns applyOperation()'s result.
 */
function dispatchOp(op) {
  const result = applyOperation(state.work, op, { now: op.at });
  // A locally generated add ID must travel with the queued Op so replaying it
  // against a freshly pulled workbook cannot mint a different ID mid-edit.
  if (result.applied && op.kind === 'add' && result.entry && op.entry && typeof op.entry === 'object' && !op.entry.id) {
    op.entry.id = result.entry.id;
  }
  syncStateFromWork();
  if (result.applied && (!state.connected || (state.targetKey && op.target === state.targetKey))) {
    state.pendingOps.push(op);
    savePendingOps();
  }
  saveWorkCache();
  refreshAll();
  if (state.connected && result.applied) {
    requestSync('op', { quiet: false });
  } else if (result.applied) {
    scheduleLocalDiskSave();
  }
  return result;
}

// Re-apply ops for the active target onto a work snapshot (optimistic UI).
function reapplyPendingToWork(work, target) {
  for (const op of state.pendingOps) {
    if (op.target !== target) continue;
    try { applyOperation(work, op, { now: op.at }); } catch { /* ignore malformed queued op */ }
  }
  return work;
}

function auditEventIds(work) {
  const ids = new Set();
  for (const ev of (work && Array.isArray(work.auditLog) ? work.auditLog : [])) {
    if (ev && ev.eventId) ids.add(String(ev.eventId));
  }
  return ids;
}

// True when the in-memory/localStorage workbook holds audit events that are not
// present in the workbook loaded from disk/GitHub yet.
function hasUnsyncedLocalEdits(remoteWork) {
  if (!state.work) return false;
  const remoteIds = auditEventIds(remoteWork);
  for (const ev of (state.work.auditLog || [])) {
    if (ev && ev.eventId && !remoteIds.has(String(ev.eventId))) return true;
  }
  return false;
}

// When a browser-local workbook with unsynced edits is connected to GitHub,
// queue a one-time snapshot import so those edits are committed instead of lost.
function queueLocalSnapshotImport(remoteWork) {
  if (!hasUnsyncedLocalEdits(remoteWork)) return false;
  const work = hydrateWork(state.work);
  const data = {};
  for (const ledger of LEDGER_KEYS) {
    if (Array.isArray(work[ledger])) data[ledger] = work[ledger];
  }
  if (work.lists) data.lists = work.lists;
  state.pendingOps.push({
    opId: makeId('op'),
    kind: 'import',
    data,
    actor: {
      name: state.actor.name || 'Local',
      email: state.actor.email || '',
      login: state.actor.login || ''
    },
    at: new Date().toISOString(),
    target: ''
  });
  savePendingOps();
  return true;
}

// Local-mode edits are queued with target '' so they survive reloads and can
// be replayed onto the GitHub workbook once a repository connection is added.
function adoptLocalPendingOps(target) {
  if (!target) return 0;
  let moved = 0;
  for (const op of state.pendingOps) {
    if (!op.target) { op.target = target; moved++; }
  }
  if (moved) savePendingOps();
  return moved;
}

// ---------- Connection / Setup flow ------------------------------------------------
function readSetupForm() {
  const repoParsed = parseRepoInput($('repo-input').value);
  if (!repoParsed.ok) return { ok: false, error: repoParsed.error };
  const branchRes = normalizeBranch($('branch-input').value);
  if (!branchRes.ok) return { ok: false, error: branchRes.error };
  const pathRes = normalizeWorkbookPath($('path-input').value);
  if (!pathRes.ok) return { ok: false, error: pathRes.error };
  const token = ($('token-input').value || '').trim();
  if (!token) return { ok: false, error: 'Paste your fine-grained personal access token (Contents: Read and write).' };
  const identityMode = $('identity-mode-select').value || 'auto';
  return {
    ok: true, owner: repoParsed.owner, repo: repoParsed.repo, full: repoParsed.full,
    branch: branchRes.branch, path: pathRes.path, token,
    rememberToken: !!$('remember-token-checkbox').checked, identityMode
  };
}

function readCurrentConfigInput() {
  const parsed = parseRepoInput(state.config.repo);
  if (!parsed.ok) return { ok: false, error: parsed.error };
  const branchRes = normalizeBranch(state.config.branch);
  if (!branchRes.ok) return { ok: false, error: branchRes.error };
  const pathRes = normalizeWorkbookPath(state.config.path);
  if (!pathRes.ok) return { ok: false, error: pathRes.error };
  if (!state.token) return { ok: false, error: 'No GitHub token stored. Connect in GitHub Setup first.' };
  return {
    ok: true, owner: parsed.owner, repo: parsed.repo, full: parsed.full,
    branch: branchRes.branch, path: pathRes.path, token: state.token,
    rememberToken: !!state.config.rememberToken, identityMode: state.config.identityMode
  };
}

function setConnectStatus(message, tone = 'info') {
  const el = $('connect-status');
  if (!el) return;
  if (!message) {
    el.textContent = '';
    el.className = 'hidden mt-2 rounded-lg px-3 py-2 text-xs font-medium leading-relaxed';
    return;
  }
  const tones = {
    info: 'bg-slate-50 text-slate-700 border border-slate-200',
    success: 'bg-emerald-50 text-emerald-800 border border-emerald-200',
    warning: 'bg-amber-50 text-amber-900 border border-amber-200',
    error: 'bg-rose-50 text-rose-800 border border-rose-200'
  };
  el.textContent = message;
  el.className = `mt-2 rounded-lg px-3 py-2 text-xs font-medium leading-relaxed ${tones[tone] || tones.info}`;
}

function updateIdentityPreview() {
  const el = $('identity-preview');
  if (!el) return;
  if (state.envManagedGitHub || state.runtimeManagedGitHub) {
    el.textContent = 'GitHub sync is active automatically using secure deployment secrets. Entries are stamped with your access-key identity.';
    return;
  }
  if (state.connected && state.authorized && state.user && state.user.login) {
    el.textContent = `GitHub token verified as @${state.user.login}. Entries are stamped as ${state.actor.name} from the access key.`;
    return;
  }
  el.textContent = 'App access is by access key only - no GitHub account or email verification is required. GitHub sync accepts any valid token with Contents: Read and write access (or WEALTH_TRACKER_PAT from the server .env file).';
}

function openSetupModal() {
  const modal = $('setup-modal');
  if (!modal) return; // setup UI removed — GitHub sync is automatic or local-only
  const repoInput = $('repo-input');
  const branchInput = $('branch-input');
  const pathInput = $('path-input');
  const tokenInput = $('token-input');
  const remember = $('remember-token-checkbox');
  const identity = $('identity-mode-select');
  if (repoInput) repoInput.value = state.config.repo || '';
  if (branchInput) branchInput.value = state.config.branch || DEFAULT_BRANCH;
  if (pathInput) pathInput.value = state.config.path || DEFAULT_WORKBOOK_PATH;
  if (tokenInput) {
    tokenInput.value = (state.envManagedGitHub || state.runtimeManagedGitHub) ? '' : (state.token || '');
    tokenInput.placeholder = state.envManagedGitHub
      ? 'Using WEALTH_TRACKER_PAT from server .env'
      : state.runtimeManagedGitHub
        ? 'Connected automatically via deployment secrets'
        : 'github_pat_…';
    tokenInput.type = 'password';
  }
  const toggle = $('btn-toggle-token');
  if (toggle) toggle.textContent = 'Show';
  if (remember) remember.checked = !!state.config.rememberToken;
  if (identity) {
    if (!identity.options.length) {
      identity.innerHTML = IDENTITY_MODES.map(m => `<option value="${escapeHtml(m.value)}">${escapeHtml(m.label)}</option>`).join('');
    }
    identity.value = state.config.identityMode || 'auto';
  }
  updateIdentityPreview();
  setConnectStatus('');
  modal.classList.remove('hidden');
  modal.classList.add('flex');
  setTimeout(() => { try { repoInput && repoInput.focus(); } catch { /* ignore */ } }, 30);
}

function closeSetupModal() {
  const modal = $('setup-modal');
  if (!modal) return;
  modal.classList.add('hidden');
  modal.classList.remove('flex');
}

function toggleTokenVisibility() {
  const input = $('token-input');
  const btn = $('btn-toggle-token');
  if (!input || !btn) return;
  const show = input.type === 'password';
  input.type = show ? 'text' : 'password';
  btn.textContent = show ? 'Hide' : 'Show';
}

function fillTodayInputs() {
  const today = localDateStr();
  for (const id of ['inc-date', 'exp-date', 'mar-date', 'inv-date', 'loan-start', 'lpay-date']) {
    const el = $(id);
    if (el && !el.value) el.value = today;
  }
  const asOf = $('lia-as-of');
  if (asOf && !asOf.value) asOf.value = localMonthStr();
  const fy = $('lia-pay-fy');
  if (fy && !fy.value) fy.value = currentFY();
  const setupGuide = $('setup-guide-list');
  if (setupGuide && !setupGuide.children.length) {
    setupGuide.innerHTML = SETUP_GUIDE_STEPS.map(step => `<li>${escapeHtml(step)}</li>`).join('');
  }
}

/** Switch to a freshly validated connection and show its workbook. */
async function activateConnection({ input, user, fileResult, work }) {
  const nextConfig = {
    repo: input.full, branch: input.branch, path: input.path,
    identityMode: input.identityMode, rememberToken: !!input.rememberToken
  };
  saveConfig(nextConfig);
  state.envManagedGitHub = false;
  state.runtimeManagedGitHub = false;
  state.token = input.token;
  setStoredToken(input.token, !!input.rememberToken);
  state.connected = true;
  state.targetKey = makeRepoKey({ owner: input.owner, repo: input.repo, branch: input.branch, path: input.path });
  state.user = user;
  persistUserCache(user);
  state.actor = state.accessGrant ? actorFromGrant(state.accessGrant) : resolveActor(user, nextConfig.identityMode);
  state.sessionId = newSessionId(); // fresh in-memory session per page load / connection
  state.remoteSha = fileResult.sha || '';
  state.missingWorkbook = false;
  state.syncError = '';
  state.conflictRetrying = false;
  state.isOnline = (typeof navigator === 'undefined' || navigator.onLine !== false);
  const meta = state.syncMeta && state.syncMeta[state.targetKey] ? state.syncMeta[state.targetKey] : null;
  state.lastSyncedAt = meta ? meta.at : '';
  adoptLocalPendingOps(state.targetKey);
  const nextWork = hydrateWork(work);
  reapplyPendingToWork(nextWork, state.targetKey);
  state.work = hydrateWork(nextWork);
  syncStateFromWork();
  saveWorkCache();
  setGateStatus('');
  updateAuthGateUI();
  startHeartbeat();
  refreshAll();
}

async function validateGitHubTarget(client, input) {
  let verified;
  try { verified = await verifyAuthorizedUser(client); }
  catch (err) {
    if (err instanceof UiError) throw err;
    if (isNotFoundError(err) || err.code === 'AUTH') {
      throw new UiError('GitHub rejected the token (401 Unauthorized). Check that you pasted the full fine-grained token and that it has not expired.');
    }
    throw err;
  }
  const user = verified.user;
  try { await client.getRepo(input.owner, input.repo); }
  catch (err) {
    if (isNotFoundError(err)) {
      throw new UiError(`Repository "${input.full}" was not found, or your token does not have access to it. For a fine-grained token, select the repository under "Only select repositories".`);
    }
    if (err.code === 'AUTH') throw new UiError('GitHub rejected the token (401 Unauthorized). Check the token and try again.');
    throw err;
  }
  try { await client.getBranch(input.owner, input.repo, input.branch); }
  catch (err) {
    if (isNotFoundError(err)) throw new UiError(`Branch "${input.branch}" was not found in ${input.full}. Check the branch name (usually "main").`);
    throw err;
  }
  return user;
}

async function handleConnect() {
  const btn = $('btn-connect');
  if (!btn || btn.disabled) return;
  const input = readSetupForm();
  if (!input.ok) {
    setConnectStatus(input.error, 'error');
    showToast('Check the setup details — see the dialog.', 'error');
    return;
  }
  const originalLabel = btn.textContent;
  btn.disabled = true;
  btn.textContent = 'Connecting…';
  setConnectStatus('Checking token, repository, branch and workbook…', 'info');
  try {
    const client = new GitHubClient({ token: input.token });
    const user = await validateGitHubTarget(client, input);

    let file;
    try {
      file = await client.getFile(input.owner, input.repo, input.path, input.branch);
    } catch (err) {
      if (isNotFoundError(err)) {
        setConnectStatus(
          `Token and repository are valid, but "${input.path}" does not exist in ${input.full}@${input.branch} yet. ` +
          'Nothing was created. Click "Create workbook in repo" below to create it once from this device\'s current data.',
          'warning'
        );
        showToast('Workbook not found — use "Create workbook in repo".', 'warning');
        return;
      }
      throw err;
    }

    let parsed;
    try { parsed = await parseWorkbook(EXCELJS(), file.bytes); }
    catch (err) {
      if (err instanceof InvalidWorkbookError) {
        throw new UiError(`The file at "${input.path}" is not a recognised tracker workbook: ${err.message} Nothing was changed.`);
      }
      throw new UiError(`The file at "${input.path}" could not be read as an .xlsx workbook. Nothing was changed.`);
    }

    const remoteWork = parsedToWork(parsed, createInitialWork());
    queueLocalSnapshotImport(remoteWork);
    await activateConnection({ input, user, fileResult: file, work: remoteWork });
    const syncRes = await requestSync('connect', { quiet: true });
    if (!syncRes || !syncRes.ok) {
      const reasonText = (syncRes && syncRes.message) || state.syncError || 'the first sync did not complete';
      setConnectStatus(
        `Connected as ${actorLabel(state.actor)} (saved on this device), but the first sync did not complete: ${reasonText} ` +
        'No changes were lost — they stay queued and will retry with Sync.',
        'warning'
      );
      showToast('Connected, but sync failed — changes stay queued.', 'warning');
      return;
    }
    setConnectStatus('');
    closeSetupModal();
    showToast(`Connected as ${actorLabel(state.actor)} (GitHub @${user.login}). Workbook loaded from GitHub.`, 'success');
  } catch (err) {
    const message = err instanceof UiError ? err.message : (err && err.code === 'INVALID_WORKBOOK' ? err.message : friendlyGitHubError(err));
    setConnectStatus(message, 'error');
    showToast('Could not connect to GitHub — see the dialog.', 'error');
  } finally {
    btn.disabled = false;
    btn.textContent = originalLabel;
  }
}

async function handleCreateWorkbook({ fromBanner = false, trigger = null } = {}) {
  const btn = trigger || (fromBanner ? $('btn-banner-create') : $('btn-create-workbook'));
  if (btn && btn.disabled) return;
  const input = fromBanner ? readCurrentConfigInput() : readSetupForm();
  if (!input.ok) {
    if (fromBanner) { showToast(input.error, 'error'); openSetupModal(); }
    else { setConnectStatus(input.error, 'error'); showToast('Check the setup details — see the dialog.', 'error'); }
    return;
  }
  const originalLabel = btn ? btn.textContent : '';
  if (btn) { btn.disabled = true; btn.textContent = 'Checking GitHub…'; }
  if (!fromBanner) setConnectStatus('Checking GitHub before creating anything…', 'info');
  try {
    const client = new GitHubClient({ token: input.token });
    const user = await validateGitHubTarget(client, input);

    // ALWAYS check first — never overwrite an existing workbook.
    let existing = null;
    let exists = false;
    try { existing = await client.getFile(input.owner, input.repo, input.path, input.branch); exists = true; }
    catch (err) { if (!isNotFoundError(err)) throw err; }

    if (exists) {
      let parsed;
      try { parsed = await parseWorkbook(EXCELJS(), existing.bytes); }
      catch (err) {
        if (err instanceof InvalidWorkbookError) throw new UiError(`A file already exists at "${input.path}" and was NOT overwritten, but it is not a recognised tracker workbook: ${err.message}`);
        throw new UiError(`A file already exists at "${input.path}" and was NOT overwritten, but it could not be read as an .xlsx workbook.`);
      }
      if (!fromBanner) setConnectStatus(`Workbook already exists at ${input.full}@${input.branch}:${input.path} — nothing was overwritten. Loading the existing workbook instead.`, 'info');
      const remoteWork = parsedToWork(parsed, createInitialWork());
      queueLocalSnapshotImport(remoteWork);
      await activateConnection({ input, user, fileResult: existing, work: remoteWork });
      const syncRes = await requestSync('connect', { quiet: true });
      if (syncRes && syncRes.ok) {
        closeSetupModal();
        showToast('Workbook already existed — loaded it instead (nothing was overwritten).', 'success');
      } else if (!fromBanner) {
        setConnectStatus(`Loaded the existing workbook, but syncing failed: ${(syncRes && syncRes.message) || state.syncError || 'unknown error'}. Changes stay queued and will retry with Sync.`, 'warning');
      }
      return;
    }

    // No file yet — create from this device's current data.
    if (btn) btn.textContent = 'Creating workbook…';
    const localWork = hydrateWork(state.work);
    const buffer = await buildWorkbookBuffer(EXCELJS(), localWork, { generatedAt: new Date().toISOString() });
    const creator = resolveActor(user, input.identityMode);
    let putRes;
    try {
      putRes = await client.putFile(input.owner, input.repo, input.path, {
        contentBase64: bytesToBase64(buffer),
        message: `Create workbook — ${APP_TITLE} (${creator.name || creator.login})`,
        branch: input.branch
      });
    } catch (err) {
      if (isConflictError(err)) {
        throw new UiError(`A file appeared at "${input.path}" at the same moment. Nothing was overwritten — click "Save & Connect" to load the existing workbook.`);
      }
      throw err;
    }

    await activateConnection({
      input, user,
      fileResult: { sha: putRes.sha || '', htmlUrl: putRes.htmlUrl || '', size: putRes.size || 0 },
      work: localWork
    });
    const syncRes = await requestSync('connect', { quiet: true });
    if (!syncRes || !syncRes.ok) {
      const reasonText = (syncRes && syncRes.message) || state.syncError || 'the first sync did not complete';
      setConnectStatus(`Workbook was created at ${input.full}@${input.branch}:${input.path} and connected as ${actorLabel(state.actor)}, but the first sync failed: ${reasonText}`, 'warning');
      showToast('Workbook created, but the first sync failed — changes stay queued.', 'warning');
      return;
    }
    closeSetupModal();
    showToast(`Created ${input.path} in ${input.full}@${input.branch} and connected as ${actorLabel(state.actor)}.`, 'success');
  } catch (err) {
    const message = err instanceof UiError ? err.message : friendlyGitHubError(err);
    if (!fromBanner) setConnectStatus(message, 'error');
    showToast(message, 'error');
  } finally {
    if (btn) { btn.disabled = false; btn.textContent = originalLabel; }
  }
}

/** Finalize-only sync used while disconnecting (does not start a new session). */
async function flushFinalizesForDisconnect() {
  const target = state.targetKey;
  const input = readCurrentConfigInput();
  if (!target || !input.ok || !state.sessionId) return false;

  const finalizeEntry = {
    id: state.sessionId,
    endedAt: new Date().toISOString(),
    email: state.actor.email || '',
    target
  };
  if (!state.pendingFinalizes.some(f => f.target === target && f.id === finalizeEntry.id)) {
    state.pendingFinalizes.push(finalizeEntry);
    savePendingFinalizes();
  }

  let client;
  try { client = makeClient(); } catch { return false; }
  for (let attempt = 0; attempt <= REMOTE_RETRY_LIMIT; attempt++) {
    let file;
    try { file = await client.getFile(input.owner, input.repo, input.path, input.branch); }
    catch { return false; }
    let parsed;
    try { parsed = await parseWorkbook(EXCELJS(), file.bytes); }
    catch { return false; }
    const remoteWork = parsedToWork(parsed, createInitialWork());
    const finals = state.pendingFinalizes.filter(f => f.target === target);
    const resolvedIds = new Set();
    let dirty = false;
    for (const f of finals) {
      const res = finalizeAccessSession(remoteWork, { sessionId: f.id, endedAt: f.endedAt, email: f.email });
      resolvedIds.add(f.id);
      if (res && res.changed) dirty = true;
    }
    const swept = sweepStaleSessions(remoteWork, new Date().toISOString());
    try {
      if (dirty || swept > 0) {
        const buffer = await buildWorkbookBuffer(EXCELJS(), remoteWork, {});
        await client.putFile(input.owner, input.repo, input.path, {
          contentBase64: bytesToBase64(buffer),
          message: `${actorLabel(state.actor)}: Close access session — ${APP_TITLE}`,
          sha: file.sha, branch: input.branch
        });
      }
      state.pendingFinalizes = state.pendingFinalizes.filter(f => !(f.target === target && resolvedIds.has(f.id)));
      savePendingFinalizes();
      reapplyPendingToWork(remoteWork, target);
      state.work = hydrateWork(remoteWork);
      syncStateFromWork();
      saveWorkCache();
      return true;
    } catch (err) {
      if (isConflictError(err) && attempt < REMOTE_RETRY_LIMIT) {
        await delay(200 * (attempt + 1));
        continue;
      }
      return false;
    }
  }
  return false;
}

async function handleDisconnect() {
  const btn = $('btn-disconnect');
  if (!btn || btn.disabled) return;
  const originalLabel = btn.textContent;
  btn.disabled = true;
  btn.textContent = 'Disconnecting…';
  try {
    if (syncPromise) { try { await syncPromise; } catch { /* ignore */ } }
    if (state.connected) {
      try { await flushFinalizesForDisconnect(); } catch { /* finalize stays queued for next connect */ }
    }
    state.connected = false;
    state.envManagedGitHub = false;
    state.runtimeManagedGitHub = false;
    state.token = '';
    clearStoredToken();
    removeKey(EXTRA_KEYS.user);
    state.user = null;
    state.actor = state.accessGrant ? actorFromGrant(state.accessGrant) : LOCAL_ACTOR;
    state.targetKey = '';
    state.remoteSha = '';
    state.syncError = '';
    state.missingWorkbook = false;
    state.conflictRetrying = false;
    // Rotate the session id so post-disconnect local tracking starts a fresh
    // Access Log row instead of reviving the finalized workbook session.
    state.sessionId = newSessionId();
    if (state.accessGrant) touchLocalSession();
    stopHeartbeat();
    syncStateFromWork();
    const tokenInput = $('token-input');
    if (tokenInput) { tokenInput.value = ''; tokenInput.type = 'password'; }
    const toggle = $('btn-toggle-token');
    if (toggle) toggle.textContent = 'Show';
    closeSetupModal();
    if (state.accessGrant) {
      // Access-key session continues — only GitHub sync stopped.
      setGateStatus('');
      refreshAll();
      showToast('GitHub disconnected — data now saves in this browser only. Use Lock to sign out completely.', 'info');
    } else {
      setGateStatus('Signed out. Enter your access key to continue.', 'info');
      updateAuthGateUI();
      refreshAll();
      showToast('Signed out.', 'info');
    }
  } finally {
    btn.disabled = false;
    btn.textContent = originalLabel;
  }
}

// ---------- Access-key gate & local access sessions -----------------------------
// Every unlock creates a session row (who, loginAt, lastSeenAt, timeSpent,
// status) kept in localStorage so sign-ins are tracked even without GitHub.
// The same sessionId is reused for the workbook Access Log row when connected,
// so Activity & Access can merge both sources without duplicates.
function persistLocalSessions() {
  writeJson(STORAGE_KEYS.accessSessions, state.localSessions);
}

function findLocalSession(sessionId) {
  return state.localSessions.find(s => s.sessionId === sessionId) || null;
}

function touchLocalSession() {
  if (!state.authorized || !state.sessionId) return;
  const nowIso = new Date().toISOString();
  let row = findLocalSession(state.sessionId);
  if (!row) {
    row = {
      sessionId: state.sessionId,
      user: state.actor.name || 'Unknown',
      email: state.actor.email || '',
      loginAt: nowIso, lastSeenAt: nowIso, endedAt: '',
      timeSpent: '0s', timeSpentMinutes: 0, status: 'Active'
    };
    state.localSessions.push(row);
  }
  row.user = state.actor.name || row.user;
  row.email = state.actor.email || row.email;
  row.lastSeenAt = nowIso;
  const elapsed = minutesBetween(row.loginAt, nowIso);
  row.timeSpent = elapsed.timeSpent;
  row.timeSpentMinutes = elapsed.minutes;
  row.status = 'Active';
  row.endedAt = '';
  persistLocalSessions();
}

function endLocalSession(endedAt = new Date().toISOString()) {
  const row = findLocalSession(state.sessionId);
  if (!row) { persistLocalSessions(); return; }
  if (String(row.status).toLowerCase() !== 'ended') {
    const elapsed = minutesBetween(row.loginAt, endedAt);
    row.lastSeenAt = endedAt;
    row.endedAt = endedAt;
    row.timeSpent = elapsed.timeSpent;
    row.timeSpentMinutes = elapsed.minutes;
    row.status = 'Ended';
  }
  persistLocalSessions();
}

// Sessions whose tab was closed without a clean pagehide are closed at their
// last heartbeat once silent for longer than STALE_SESSION_MS.
function sweepLocalSessions() {
  const nowMs = Date.now();
  let changed = false;
  for (const row of state.localSessions) {
    if (String(row.status).toLowerCase() !== 'active') continue;
    const lastMs = Date.parse(row.lastSeenAt || row.loginAt || '');
    if (!Number.isFinite(lastMs) || nowMs - lastMs <= STALE_SESSION_MS) continue;
    const elapsed = minutesBetween(row.loginAt, row.lastSeenAt || row.loginAt);
    row.timeSpent = elapsed.timeSpent;
    row.timeSpentMinutes = elapsed.minutes;
    row.endedAt = row.lastSeenAt || row.loginAt;
    row.status = 'Ended';
    changed = true;
  }
  if (changed) persistLocalSessions();
}

function startLocalHeartbeat() {
  stopLocalHeartbeat();
  touchLocalSession();
  state.localHeartbeatTimer = setInterval(() => {
    if (!state.authorized) return;
    if (typeof document !== 'undefined' && document.visibilityState === 'hidden') return;
    touchLocalSession();
  }, ACCESS_HEARTBEAT_MS);
}

function stopLocalHeartbeat() {
  if (state.localHeartbeatTimer) {
    clearInterval(state.localHeartbeatTimer);
    state.localHeartbeatTimer = null;
  }
}

async function handleGateUnlock(e) {
  if (e) e.preventDefault();
  const input = $('gate-key-input');
  const btn = $('btn-gate-unlock');
  const key = input ? input.value : '';
  setGateStatus('');
  if (!String(key).trim()) {
    setGateStatus('Enter your personal access key to unlock the tracker.', 'warning');
    return;
  }
  if (btn) { btn.disabled = true; btn.textContent = 'Checking…'; }
  try {
    const identity = await identifyAccessKey(key);
    if (!identity) {
      setGateStatus('Incorrect access key — use the key shared with you.', 'error');
      if (input) { input.value = ''; input.focus(); }
      return;
    }
    state.accessGrant = { name: identity.name, admin: !!identity.admin, at: new Date().toISOString() };
    state.authorized = true;
    state.actor = actorFromGrant(state.accessGrant);
    state.sessionId = newSessionId();
    if (input) input.value = '';
    await loadServerConfigAndConnect();
    setGateStatus('');
    updateAuthGateUI();
    startLocalHeartbeat();
    refreshAll();
    showToast(`Welcome, ${identity.name}. Your sign-in is tracked under Activity & Access.`, 'success');
    if (state.connected) {
      requestSync('load', { quiet: true });
    } else {
      tryAutoLoadSiteWorkbook();
    }
  } finally {
    if (btn) { btn.disabled = false; btn.textContent = 'Unlock tracker'; }
  }
}

// Lock = full sign-out: ends the tracked session, drops the access-key grant
// and any GitHub token, and returns to the access-key screen.
async function handleLock() {
  const btn = $('btn-lock');
  if (btn && btn.disabled) return;
  if (btn) btn.disabled = true;
  try {
    if (syncPromise) { try { await syncPromise; } catch { /* ignore */ } }
    if (state.connected) {
      try { await flushFinalizesForDisconnect(); } catch { /* finalize stays queued */ }
    }
    endLocalSession();
    stopLocalHeartbeat();
    stopHeartbeat();
    state.accessGrant = null;
    removeKey(STORAGE_KEYS.accessGrant);
    state.authorized = false;
    state.connected = false;
    state.envManagedGitHub = false;
    state.runtimeManagedGitHub = false;
    state.token = '';
    clearStoredToken();
    removeKey(EXTRA_KEYS.user);
    state.user = null;
    state.actor = LOCAL_ACTOR;
    state.targetKey = '';
    state.remoteSha = '';
    state.syncError = '';
    state.missingWorkbook = false;
    state.conflictRetrying = false;
    state.sessionId = newSessionId();
    closeSetupModal();
    setGateStatus('Locked. Enter an access key to continue.', 'info');
    updateAuthGateUI();
    refreshAll();
    showToast('Tracker locked.', 'info');
  } finally {
    if (btn) btn.disabled = false;
  }
}

// ---------- Heartbeat, pagehide finalize & online/offline ---------------------------
function startHeartbeat() {
  stopHeartbeat();
  state.heartbeatTimer = setInterval(() => {
    if (!state.connected || !state.authorized) return;
    if (typeof document !== 'undefined' && document.visibilityState === 'hidden') return;
    requestSync('heartbeat', { quiet: true });
  }, ACCESS_HEARTBEAT_MS);
}

function stopHeartbeat() {
  if (state.heartbeatTimer) {
    clearInterval(state.heartbeatTimer);
    state.heartbeatTimer = null;
  }
}

function queueSessionFinalize() {
  if (!state.connected || !state.targetKey || !state.sessionId) return;
  const target = state.targetKey;
  const entry = {
    id: state.sessionId,
    endedAt: new Date().toISOString(),
    email: state.actor.email || '',
    target
  };
  if (!state.pendingFinalizes.some(f => f.target === target && f.id === entry.id)) {
    state.pendingFinalizes.push(entry);
    savePendingFinalizes();
  }
}

function onPageHide() {
  queueSessionFinalize();
  if (state.localDiskSync && (localSaveDirty || localSaveTimer)) flushLocalDiskSave();
  if (state.authorized) {
    touchLocalSession();
    endLocalSession();
  }
}

function onPageShow(event) {
  if (!event || !event.persisted) return;
  // Restored from the back/forward cache: the previous session was closed on
  // pagehide, so rotate to a new session row and sync.
  state.sessionId = newSessionId();
  if (state.authorized) touchLocalSession();
  if (state.connected) requestSync('pageshow', { quiet: true });
}

function onVisibilityChange() {
  if (document.visibilityState !== 'visible') return;
  if (state.authorized) touchLocalSession();
  if (!state.connected) return;
  const since = Date.now() - (state.lastHeartbeatAt || 0);
  if (!state.lastHeartbeatAt || since >= ACCESS_HEARTBEAT_MS) {
    requestSync('heartbeat', { quiet: true });
  }
}

function onOnline() {
  state.isOnline = true;
  updateConnectionUI();
  if (state.connected) requestSync('online', { quiet: false });
  else if (state.localDiskSync && state.localDiskError) flushLocalDiskSave();
}

function onOffline() {
  state.isOnline = false;
  updateConnectionUI();
  updateWorkbookInfo();
}

// ---------- Connection UI ---------------------------------------------------------
const BADGE_STYLES = {
  local: 'bg-amber-50 text-amber-700 border-amber-200',
  connected: 'bg-emerald-50 text-emerald-700 border-emerald-200',
  syncing: 'bg-indigo-50 text-indigo-700 border-indigo-200',
  offline: 'bg-rose-50 text-rose-700 border-rose-200',
  missing: 'bg-rose-50 text-rose-700 border-rose-200'
};
const DOT_STYLES = {
  local: 'bg-amber-500',
  connected: 'bg-emerald-500',
  syncing: 'bg-indigo-500 animate-pulse',
  offline: 'bg-rose-500',
  missing: 'bg-rose-500'
};

function updateConnectionUI() {
  const connected = state.connected;
  const pendingCount = pendingOpsForCurrentTarget().length;
  const offline = connected && (!!state.syncError || state.isOnline === false);
  const missing = connected && state.missingWorkbook;
  const syncing = connected && state.syncing;

  // Badge
  const badge = $('connection-badge');
  const dot = $('connection-dot');
  const label = $('connection-label');
  if (badge && dot && label) {
    let key = 'local';
    let text = 'Workbook';
    if (!connected) { key = 'local'; text = 'Workbook'; }
    else if (missing) { key = 'missing'; text = 'Workbook Missing'; }
    else if (offline) { key = 'offline'; text = 'GitHub Offline'; }
    else if (syncing) { key = 'syncing'; text = state.conflictRetrying ? 'Merging…' : 'Syncing…'; }
    else { key = 'connected'; text = 'Connected'; }
    badge.className = `inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-xs font-medium border ${BADGE_STYLES[key]}`;
    dot.className = `w-1.5 h-1.5 rounded-full ${DOT_STYLES[key]}`;
    label.textContent = text;
    badge.title = missing
      ? 'The configured workbook file was not found on GitHub'
      : offline
        ? (state.syncError || 'Browser is offline — changes are queued locally')
        : connected
          ? `Connected to ${state.config.repo}`
          : state.localDiskSync
            ? 'Workbook loaded from this site — edits are written to data/wealth-tracker.xlsx by the local dev server'
            : 'Workbook loaded from this site — edits save in this browser only (Connect GitHub to commit them)';
  }

  // Viewer pill — shows whoever is signed in via access key or GitHub
  const viewer = $('viewer-pill');
  if (viewer) {
    if (state.authorized) {
      viewer.classList.remove('hidden');
      viewer.classList.add('inline-flex');
      const name = actorLabel(state.actor);
      viewer.textContent = state.actor.login && state.actor.login !== name ? `${name} · @${state.actor.login}` : name;
      viewer.title = `Signed in as ${state.actor.name || name}${state.actor.email ? ` <${state.actor.email}>` : ''} (mode: ${state.actor.mode || state.config.identityMode})`;
    } else {
      viewer.classList.add('hidden');
      viewer.classList.remove('inline-flex');
    }
  }

  // Pending queue pill
  const pendingPill = $('pending-pill');
  const pendingCountEl = $('pending-count');
  if (pendingPill && pendingCountEl) {
    if (connected && pendingCount > 0) {
      pendingPill.classList.remove('hidden');
      pendingPill.classList.add('inline-flex');
      pendingCountEl.textContent = `${pendingCount} queued`;
      pendingPill.className = `inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-xs font-medium border ${offline ? 'bg-rose-50 text-rose-700 border-rose-200' : 'bg-amber-50 text-amber-800 border-amber-200'}`;
      pendingPill.title = offline
        ? 'Changes are queued locally and will be saved to GitHub on the next successful sync'
        : 'Changes are being saved to GitHub';
    } else {
      pendingPill.classList.add('hidden');
      pendingPill.classList.remove('inline-flex');
    }
  }

  // Sync button + spinner
  const syncBtn = $('btn-sync-now');
  const syncIcon = $('sync-icon');
  if (syncBtn) {
    if (connected) { syncBtn.classList.remove('hidden'); syncBtn.classList.add('inline-flex'); }
    else { syncBtn.classList.add('hidden'); syncBtn.classList.remove('inline-flex'); }
  }
  if (syncIcon) syncIcon.classList.toggle('animate-spin', syncing && !offline);

  // Banners
  const localBanner = $('local-banner');
  if (localBanner) localBanner.classList.toggle('hidden', connected);
  const bannerTitle = $('local-banner-title');
  const bannerText = $('local-banner-text');
  const bannerDot = $('local-banner-dot');
  if (bannerTitle) {
    bannerTitle.textContent = state.localDiskSync
      ? 'Workbook — auto-saving to data/wealth-tracker.xlsx'
      : 'Workbook — loaded from this site';
  }
  if (bannerText) {
    if (state.localDiskSync) {
      bannerText.textContent = state.localDiskError
        ? `Could not save data/wealth-tracker.xlsx: ${state.localDiskError} Use Download Excel to keep your changes.`
        : state.localDiskSaving
          ? 'Saving changes directly to data/wealth-tracker.xlsx…'
          : `Your data comes from data/wealth-tracker.xlsx and every edit is written straight back to that file by the local dev server${state.localDiskSavedAt ? ` (last saved ${formatDateTime(state.localDiskSavedAt)})` : ''}.`;
    } else {
      bannerText.textContent = 'Your data comes from data/wealth-tracker.xlsx in this repository. Edits are saved in this browser only — click Connect GitHub to commit them to the workbook automatically, or use Download Excel / Import Excel on the Overview tab.';
    }
  }
  if (bannerDot) {
    bannerDot.className = `w-2 h-2 rounded-full ${state.localDiskError ? 'bg-rose-500' : state.localDiskSync ? 'bg-emerald-500' : 'bg-amber-500'}`;
  }
  const missingBanner = $('missing-banner');
  if (missingBanner) missingBanner.classList.toggle('hidden', !missing);
  const missingText = $('missing-banner-text');
  if (missingText && missing) {
    missingText.textContent = `"${state.config.path}" was not found in ${state.config.repo}@${state.config.branch}. Create it once from this device's current data, or check the repository / branch / path in Setup. Nothing has been overwritten.`;
  }
}

// ---------- Rendering helpers ------------------------------------------------------
function updatedCell(r) {
  const by = r && r.updatedBy ? escapeHtml(r.updatedBy) : '—';
  const at = r && r.updatedAt ? formatUpdatedAt(r.updatedAt) : '—';
  return `<td class="px-4 py-3 text-xs text-slate-500 whitespace-nowrap">
    <div class="font-medium text-slate-600">${by}</div>
    <div class="text-[11px] text-slate-400">${at}</div>
  </td>`;
}

function actionsCell(type, id, { editable = false } = {}) {
  const editButton = editable ? `
    <button type="button" data-action="edit" data-type="${escapeHtml(type)}" data-id="${escapeHtml(id)}" title="Edit entry" aria-label="Edit entry" class="inline-flex items-center justify-center w-8 h-8 rounded-lg text-slate-400 hover:text-indigo-600 hover:bg-indigo-50 transition">
      <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24" aria-hidden="true"><path stroke-linecap="round" stroke-linejoin="round" d="M11 5H6a2 2 0 00-2 2v11a2 2 0 002 2h11a2 2 0 002-2v-5m-1.414-9.414a2 2 0 112.828 2.828L11.828 15H9v-2.828l8.586-8.586z" /></svg>
    </button>` : '';
  return `<td class="px-4 py-3 text-right whitespace-nowrap">
    ${editButton}
    <button type="button" data-action="delete" data-type="${escapeHtml(type)}" data-id="${escapeHtml(id)}" title="Delete entry" aria-label="Delete entry" class="inline-flex items-center justify-center w-8 h-8 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition">
      <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24" aria-hidden="true"><path stroke-linecap="round" stroke-linejoin="round" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6m1-10V4a1 1 0 00-1-1h-4a1 1 0 00-1 1v3M4 7h16" /></svg>
    </button>
  </td>`;
}

function deleteCell(type, id) {
  return actionsCell(type, id);
}

function renderBreakdownCard(title, dataMap, total, accentClass = 'bg-indigo-600') {
  const entries = Object.entries(dataMap).sort((a, b) => b[1] - a[1]);
  if (!entries.length) {
    return `<div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm"><h4 class="text-xs font-semibold text-slate-500 uppercase tracking-wide mb-2">${title}</h4><p class="text-xs text-slate-400">No entries yet.</p></div>`;
  }
  return `
    <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm">
      <h4 class="text-xs font-semibold text-slate-500 uppercase tracking-wide mb-3">${title}</h4>
      <div class="space-y-2.5">
        ${entries.map(([k, v]) => {
          const pct = total > 0 ? ((v / total) * 100).toFixed(1) : '0.0';
          return `
            <div>
              <div class="flex justify-between text-xs mb-1">
                <span class="font-medium text-slate-700">${escapeHtml(k)}</span>
                <span class="tabular-nums font-semibold text-slate-900">${formatINR(v)} <span class="text-slate-400 font-normal">(${pct}%)</span></span>
              </div>
              <div class="w-full h-1.5 bg-slate-100 rounded-full overflow-hidden">
                <div class="h-full ${accentClass} rounded-full" style="width:${Math.min(100, pct)}%"></div>
              </div>
            </div>
          `;
        }).join('')}
      </div>
    </div>
  `;
}

// ---------- TAB 1: OVERVIEW ---------------------------------------------------------
function renderOverview() {
  const ov = computeOverview(state);

  const setText = (id, text) => { const el = $(id); if (el) el.textContent = text; };
  setText('kpi-total-income', formatINR(ov.totalIncome));
  setText('kpi-total-expenses', formatINR(ov.totalExpenses));
  setText('kpi-expenses-sub', 'Need, Want & Luxury');
  setText('kpi-total-invested', formatINR(ov.totalInvested));
  setText('kpi-invested-sub', ov.preInvested > 0
    ? `Pre-marriage benchmark ${formatINR(ov.preInvested)}`
    : 'Cumulative capital deployed');
  setText('kpi-portfolio-value', formatINR(ov.portfolioValue));

  const gainEl = $('kpi-portfolio-gain');
  if (gainEl) {
    gainEl.textContent = `${ov.gain >= 0 ? '+' : ''}${formatINR(ov.gain)} (${ov.gain >= 0 ? '+' : ''}${ov.gainPct.toFixed(1)}%)`;
    gainEl.className = `mt-1 text-xs font-medium tabular-nums ${ov.gain >= 0 ? 'text-emerald-600' : 'text-rose-600'}`;
  }

  const cfEl = $('kpi-net-cashflow');
  if (cfEl) {
    cfEl.textContent = formatINR(ov.netCashflow);
    cfEl.className = `mt-1.5 text-xl font-bold tabular-nums ${ov.netCashflow >= 0 ? 'text-slate-900' : 'text-rose-600'}`;
  }
  setText('kpi-savings-rate', `${ov.savingsRate.toFixed(1)}%`);
  setText('kpi-investment-rate', `${ov.investmentRate.toFixed(1)}%`);

  // FIRE target card — shows the saved retirement corpus goal vs current corpus.
  const fireCard = $('overview-fire-card');
  if (fireCard) {
    const saved = loadFirePlan();
    if (saved && saved.corpusNeeded > 0) {
      const gap = saved.corpusNeeded - ov.portfolioValue;
      const pct = saved.corpusNeeded > 0 ? Math.max(0, Math.min(100, (ov.portfolioValue / saved.corpusNeeded) * 100)) : 0;
      fireCard.innerHTML = `
        <div class="bg-white rounded-2xl border border-emerald-200 p-5 shadow-sm">
          <div class="flex flex-wrap items-start justify-between gap-4">
            <div class="min-w-0">
              <h3 class="text-sm font-semibold text-slate-900 flex items-center gap-2">
                <span class="w-2 h-2 rounded-full bg-emerald-500"></span>
                FIRE Target — Retire ${escapeHtml(String(saved.retirementYear))}
              </h3>
              <p class="text-xs text-slate-500 mt-1">Corpus needed at retirement ${saved.endYear ? `to live till ${escapeHtml(String(saved.endYear))}` : ''} • SWP from MF corpus • ${saved.inflationPct}% inflation • ${saved.postRetPct}% post-retirement return</p>
              <div class="mt-3 flex flex-wrap gap-x-6 gap-y-2 text-sm">
                <span class="text-slate-600">Corpus needed: <strong class="text-emerald-700 tabular-nums">${formatINRCr(saved.corpusNeeded)}</strong></span>
                <span class="text-slate-600">Current corpus: <strong class="text-slate-900 tabular-nums">${formatINRCr(ov.portfolioValue)}</strong></span>
                <span class="text-slate-600">${gap > 0 ? 'To invest' : 'Surplus'}: <strong class="${gap > 0 ? 'text-amber-600' : 'text-emerald-600'} tabular-nums">${formatINRCr(Math.abs(gap))}</strong></span>
                <span class="text-slate-600">Monthly SIP: <strong class="text-indigo-600 tabular-nums">${formatINR(saved.sipNeeded)}</strong> <span class="text-[11px] text-slate-400">(grows ${saved.inflationPct}%/yr)</span></span>
              </div>
              <div class="mt-3 w-full max-w-md">
                <div class="flex justify-between text-[11px] text-slate-500 mb-1"><span>Corpus progress</span><span class="tabular-nums">${pct.toFixed(1)}%</span></div>
                <div class="h-2 rounded-full bg-slate-100 overflow-hidden">
                  <div class="h-full bg-emerald-500 rounded-full transition-all" style="width:${pct}%"></div>
                </div>
              </div>
            </div>
            <button type="button" data-tab="fire" class="shrink-0 px-4 py-2 rounded-lg text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white shadow-sm transition">Open FIRE Calculator</button>
          </div>
        </div>`;
    } else {
      fireCard.innerHTML = `
        <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm flex flex-wrap items-center justify-between gap-3">
          <div>
            <h3 class="text-sm font-semibold text-slate-900">FIRE Target</h3>
            <p class="text-xs text-slate-500 mt-1">No retirement target set yet. Compute your FIRE number — corpus needed, SIP required and the SWP schedule — then pin it here.</p>
          </div>
          <button type="button" data-tab="fire" class="px-4 py-2 rounded-lg text-xs font-semibold bg-slate-900 hover:bg-slate-800 text-white shadow-sm transition">Open FIRE Calculator</button>
        </div>`;
    }
  }

  const loanEl = $('kpi-loan-outstanding');
  if (loanEl) {
    loanEl.textContent = Number.isInteger(ov.totalLiabilitiesOutstanding)
      ? formatINR(ov.totalLiabilitiesOutstanding)
      : formatINR2(ov.totalLiabilitiesOutstanding);
  }
  const loanSub = $('kpi-loan-sub');
  if (loanSub) {
    const parts = [];
    if (ov.liabilitiesOutstanding > 0) {
      parts.push(ov.latestAsOf ? `Debt as of ${formatMonthLabel(ov.latestAsOf)}` : 'Includes tracked debt');
    }
    if (ov.outstandingGiven > 0) parts.push(`Receivable ${formatINR(ov.outstandingGiven)}`);
    if (ov.emiOutflow > 0) parts.push(`EMI ${formatINR(ov.emiOutflow)}/mo`);
    loanSub.textContent = parts.length
      ? parts.join(' • ')
      : ((state.loans.length || state.liabilities.length) ? 'All liabilities closed' : 'No active liabilities');
  }

  // Charts are only instantiated while the Overview tab is visible. Creating a
  // Chart.js instance inside a display:none panel yields a 0×0 canvas, so when
  // the tab is hidden we destroy stale instances and rebuild on tab switch.
  const overviewVisible = !!($('tab-overview') && !$('tab-overview').classList.contains('hidden'));

  const renderChart = (key, canvasId, config, isEmpty = false) => {
    if (state.charts[key]) {
      state.charts[key].destroy();
      delete state.charts[key];
    }
    const canvas = $(canvasId);
    if (!canvas) return;
    const wrap = canvas.parentElement;
    let emptyEl = wrap.querySelector('.chart-empty');
    if (isEmpty) {
      canvas.classList.add('hidden');
      if (!emptyEl) {
        emptyEl = document.createElement('div');
        emptyEl.className = 'chart-empty absolute inset-0 flex flex-col items-center justify-center gap-1 text-center text-xs text-slate-400';
        emptyEl.innerHTML = '<span class="font-medium text-slate-500">No data yet</span><span>Add entries to see this chart.</span>';
        wrap.appendChild(emptyEl);
      }
      return;
    }
    canvas.classList.remove('hidden');
    if (emptyEl) emptyEl.remove();
    if (!overviewVisible || typeof globalThis.Chart === 'undefined') return;
    state.charts[key] = new globalThis.Chart(canvas, config);
  };

  // Overview asset views count only the real portfolio: Post-Marriage holdings
  // plus Real Estate (the 2 BHK flat). Pre-Marriage rows are benchmark mirrors.
  const portfolioInvestments = state.investments.filter(r => {
    const p = investmentPhase(r);
    return p === 'Post-Marriage' || p === 'Real Estate';
  });
  const incBySource = groupSum(state.income, r => r.source, r => r.amount);
  const expByTier = groupSum(state.expenses, r => r.tier, r => r.amount);
  const invByCat = groupSum(portfolioInvestments, r => r.category, r => r.current);
  const incByOwner = groupSum(state.income, r => r.owner, r => r.amount);
  const invByOwner = groupSum(portfolioInvestments, r => r.owner, r => r.current);

  const palette = ['#4f46e5', '#10b981', '#f59e0b', '#0ea5e9', '#8b5cf6', '#ec4899', '#14b8a6', '#64748b'];

  renderChart('incSource', 'chart-income-source', {
    type: 'doughnut',
    data: {
      labels: Object.keys(incBySource),
      datasets: [{ data: Object.values(incBySource), backgroundColor: palette, borderWidth: 0 }]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      plugins: { legend: { position: 'right', labels: { boxWidth: 10, font: { size: 11 } } } },
      cutout: '62%'
    }
  }, Object.keys(incBySource).length === 0);

  const tierColor = { Need: '#10b981', Want: '#f59e0b', Luxury: '#e11d48' };
  const expTierKeys = Object.keys(expByTier);
  renderChart('expTier', 'chart-expenses-tier', {
    type: 'bar',
    data: {
      labels: expTierKeys,
      datasets: [{ label: 'Expenses (₹)', data: expTierKeys.map(k => expByTier[k]), backgroundColor: expTierKeys.map(k => tierColor[k] || '#64748b'), borderRadius: 8 }]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      scales: { y: { beginAtZero: true, grid: { color: chartGridColor() } }, x: { grid: { display: false } } }
    }
  }, Object.keys(expByTier).length === 0);

  renderChart('invCat', 'chart-investments-category', {
    type: 'bar',
    data: {
      labels: Object.keys(invByCat),
      datasets: [{ label: 'Current Value (₹)', data: Object.values(invByCat), backgroundColor: '#4f46e5', borderRadius: 6 }]
    },
    options: {
      indexAxis: 'y', responsive: true, maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      scales: { x: { beginAtZero: true, grid: { color: chartGridColor() } }, y: { grid: { display: false }, ticks: { font: { size: 10 } } } }
    }
  }, Object.keys(invByCat).length === 0);

  const owners = [...new Set([...Object.keys(incByOwner), ...Object.keys(invByOwner)])];
  renderChart('ownerSplit', 'chart-owner-split', {
    type: 'bar',
    data: {
      labels: owners,
      datasets: [
        { label: 'Income (₹)', data: owners.map(o => incByOwner[o] || 0), backgroundColor: '#10b981', borderRadius: 6 },
        { label: 'Portfolio (₹)', data: owners.map(o => invByOwner[o] || 0), backgroundColor: '#4f46e5', borderRadius: 6 }
      ]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      plugins: { legend: { position: 'top', labels: { boxWidth: 10, font: { size: 11 } } } },
      scales: { y: { beginAtZero: true, grid: { color: chartGridColor() } }, x: { grid: { display: false } } }
    }
  }, owners.length === 0);

  // ----- Spending analysis: FY-wise monthly flow ------------------------------
  const monthAgg = {};
  const bumpMonth = (k, field, amt) => {
    if (!k) return;
    const m = monthAgg[k] || (monthAgg[k] = { income: 0, expense: 0 });
    m[field] += amt;
  };
  state.income.forEach(r => bumpMonth(getMonthKey(r.date), 'income', Number(r.amount) || 0));
  state.expenses.forEach(r => bumpMonth(getMonthKey(r.date), 'expense', Number(r.amount) || 0));
  const months = Object.keys(monthAgg).sort();
  const monthTick = (k) => {
    const [y, m] = k.split('-');
    const d = new Date(Number(y), Number(m) - 1, 1);
    return `${d.toLocaleString('en-IN', { month: 'short' })}’${y.slice(2)}`;
  };
  renderChart('monthlyFlow', 'chart-monthly-flow', {
    type: 'bar',
    data: {
      labels: months.map(monthTick),
      datasets: [
        { label: 'Income (₹)', data: months.map(k => monthAgg[k].income), backgroundColor: '#10b981', borderRadius: 4 },
        { label: 'Spending (₹)', data: months.map(k => monthAgg[k].expense), backgroundColor: '#f59e0b', borderRadius: 4 }
      ]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      plugins: { legend: { position: 'top', labels: { boxWidth: 10, font: { size: 11 } } } },
      scales: { y: { beginAtZero: true, grid: { color: chartGridColor() } }, x: { grid: { display: false }, ticks: { font: { size: 10 } } } }
    }
  }, months.length === 0);

  // FY summary table
  const fyAgg = {};
  months.forEach(k => {
    const fy = fyForDate(`${k}-01`) || 'Unknown';
    const a = fyAgg[fy] || (fyAgg[fy] = { income: 0, expense: 0, months: 0 });
    a.income += monthAgg[k].income;
    a.expense += monthAgg[k].expense;
    a.months += 1;
  });
  const fyHost = $('overview-fy-table');
  if (fyHost) {
    const fyRows = Object.entries(fyAgg).sort((a, b) => a[0].localeCompare(b[0]));
    fyHost.innerHTML = fyRows.length ? `
      <table class="w-full text-left text-xs">
        <thead>
          <tr class="text-slate-500 uppercase tracking-wide border-b border-slate-200">
            <th class="py-2 pr-4 font-semibold">Financial Year</th>
            <th class="py-2 pr-4 font-semibold text-right">Months</th>
            <th class="py-2 pr-4 font-semibold text-right">Income</th>
            <th class="py-2 pr-4 font-semibold text-right">Spending</th>
            <th class="py-2 pr-4 font-semibold text-right">Net</th>
            <th class="py-2 font-semibold text-right">Savings Rate</th>
          </tr>
        </thead>
        <tbody class="divide-y divide-slate-100">
          ${fyRows.map(([fy, a]) => {
            const net = a.income - a.expense;
            const rate = a.income > 0 ? (net / a.income) * 100 : 0;
            return `<tr>
              <td class="py-2 pr-4 font-semibold text-slate-800 whitespace-nowrap">${escapeHtml(formatFY(fy))}</td>
              <td class="py-2 pr-4 text-right text-slate-600 tabular-nums">${a.months}</td>
              <td class="py-2 pr-4 text-right tabular-nums text-emerald-700">${formatINR(a.income)}</td>
              <td class="py-2 pr-4 text-right tabular-nums text-amber-700">${formatINR(a.expense)}</td>
              <td class="py-2 pr-4 text-right tabular-nums font-semibold ${net >= 0 ? 'text-emerald-600' : 'text-rose-600'}">${formatINR(net)}</td>
              <td class="py-2 text-right tabular-nums font-semibold ${rate >= 0 ? 'text-emerald-600' : 'text-rose-600'}">${rate.toFixed(1)}%</td>
            </tr>`;
          }).join('')}
        </tbody>
      </table>` : '<p class="text-xs text-slate-400">No income or expense data yet.</p>';
  }

  // Top spending — categories and individual items
  const expGrand = Object.values(groupSum(state.expenses, r => r.category, r => r.amount)).reduce((s, v) => s + v, 0) || 1;
  const topSpendList = (title, rawMap) => {
    const map = {};
    Object.entries(rawMap || {}).forEach(([k, v]) => { if (k && String(k).trim()) map[k] = v; });
    const entries = Object.entries(map).sort((a, b) => b[1] - a[1]).slice(0, 8);
    if (!entries.length) return `<div><h4 class="text-xs font-semibold text-slate-500 uppercase tracking-wide mb-2">${title}</h4><p class="text-xs text-slate-400">No data yet.</p></div>`;
    return `<div>
      <h4 class="text-xs font-semibold text-slate-500 uppercase tracking-wide mb-2">${title}</h4>
      <div class="space-y-1.5">
        ${entries.map(([k, v]) => {
          const pct = (v / expGrand) * 100;
          return `<div class="flex items-baseline justify-between gap-3 text-xs">
            <span class="text-slate-700 truncate">${escapeHtml(k)}</span>
            <span class="tabular-nums whitespace-nowrap"><span class="font-semibold text-slate-900">${formatINR(v)}</span> <span class="text-slate-400">(${pct.toFixed(1)}%)</span></span>
          </div>`;
        }).join('')}
      </div>
    </div>`;
  };
  const topHost = $('overview-top-spending');
  if (topHost) {
    topHost.innerHTML = `<div class="grid grid-cols-1 sm:grid-cols-2 gap-5">` +
      topSpendList('By Category', groupSum(state.expenses, r => r.category, r => r.amount)) +
      topSpendList('By Item', groupSum(state.expenses, r => r.item, r => r.amount)) +
      `</div>`;
  }

  // Need vs Want vs Luxury totals
  const tierMap = groupSum(state.expenses, r => r.tier, r => r.amount);
  const tierTotal = Object.values(tierMap).reduce((s, v) => s + v, 0) || 1;
  const tierPalette = { Need: '#10b981', Want: '#f59e0b', Luxury: '#e11d48' };
  const tierHost = $('overview-tier-totals');
  if (tierHost) {
    tierHost.innerHTML = ['Need', 'Want', 'Luxury'].map(t => {
      const v = tierMap[t] || 0;
      const pct = (v / tierTotal) * 100;
      return `<div>
        <div class="flex justify-between text-xs mb-1">
          <span class="font-medium text-slate-700">${t}</span>
          <span class="tabular-nums"><span class="font-semibold text-slate-900">${formatINR(v)}</span> <span class="text-slate-400">(${pct.toFixed(1)}%)</span></span>
        </div>
        <div class="h-2.5 rounded-full bg-slate-100 overflow-hidden">
          <div class="h-full rounded-full" style="width:${Math.min(100, pct)}%;background:${tierPalette[t] || '#64748b'}"></div>
        </div>
      </div>`;
    }).join('');
  }

  // Where the money goes — expenses vs loans vs liabilities vs investments
  const loanOut = (state.loans || [])
    .filter(l => loanDirectionLabel(l.direction) !== 'Given')
    .reduce((s, l) => s + computeLoanTotals(l, state.loanPayments).totalPaid, 0);
  const liaOut = (state.liabilityPayments || [])
    .reduce((s, p) => s + (Number(p.principal) || 0) + (Number(p.interest) || 0), 0);
  const outflowHost = $('overview-outflow');
  if (outflowHost) {
    const incomeBase = ov.totalIncome > 0 ? ov.totalIncome : 1;
    const outRows = [
      ['Expenses (Need / Want / Luxury)', ov.totalExpenses, '#f59e0b'],
      ['Loan / EMI payments', loanOut, '#14b8a6'],
      ['Liability repayments', liaOut, '#e11d48'],
      ['Investments deployed', ov.totalInvested, '#6366f1']
    ];
    outflowHost.innerHTML = outRows.map(([label, val, color]) => {
      const pctIncome = (val / incomeBase) * 100;
      return `<div>
        <div class="flex justify-between text-xs mb-1">
          <span class="font-medium text-slate-700">${label}</span>
          <span class="tabular-nums"><span class="font-semibold text-slate-900">${formatINR(val)}</span> <span class="text-slate-400">• ${pctIncome.toFixed(0)}% of income</span></span>
        </div>
        <div class="h-2.5 rounded-full bg-slate-100 overflow-hidden">
          <div class="h-full rounded-full" style="width:${Math.min(100, pctIncome)}%;background:${color}"></div>
        </div>
      </div>`;
    }).join('');
  }
}

// ---------- TAB 2: INCOME ------------------------------------------------------------
function renderIncomeTab() {
  const q = ($('inc-search').value || '').toLowerCase();
  const fOwner = $('inc-filter-owner').value;
  const fSource = $('inc-filter-source').value;
  const fMonth = $('inc-filter-month').value;

  const filtered = state.income.filter(r =>
    (!fOwner || r.owner === fOwner) &&
    (!fSource || r.source === fSource) &&
    (!fMonth || getMonthKey(r.date) === fMonth) &&
    (!q || (r.description || '').toLowerCase().includes(q) || (r.notes || '').toLowerCase().includes(q))
  );

  const total = filtered.reduce((s, r) => s + Number(r.amount || 0), 0);
  $('income-summary-cards').innerHTML =
    renderBreakdownCard('By Owner', groupSum(filtered, r => r.owner, r => r.amount), total, 'bg-emerald-500') +
    renderBreakdownCard('By Source', groupSum(filtered, r => r.source, r => r.amount), total, 'bg-indigo-500') +
    renderBreakdownCard('By Month', groupSum(filtered, r => getMonthKey(r.date), r => r.amount), total, 'bg-sky-500');

  $('income-table-body').innerHTML = filtered.length ? filtered.map(r => `
    <tr class="hover:bg-slate-50 transition">
      <td class="px-4 py-3 text-xs text-slate-600 whitespace-nowrap">${escapeHtml(r.date)}</td>
      <td class="px-4 py-3"><span class="px-2 py-0.5 rounded-full text-xs font-medium bg-slate-100 text-slate-700">${escapeHtml(r.owner)}</span></td>
      <td class="px-4 py-3"><span class="px-2 py-0.5 rounded-full text-xs font-medium bg-emerald-50 text-emerald-700">${escapeHtml(r.source)}</span></td>
      <td class="px-4 py-3 font-medium text-slate-900">${escapeHtml(r.description)}</td>
      <td class="px-4 py-3 text-right font-semibold text-emerald-600 tabular-nums">${formatINR(r.amount)}</td>
      <td class="px-4 py-3 text-xs text-slate-500">${escapeHtml(r.notes || '—')}</td>
      ${updatedCell(r)}
      ${deleteCell('income', r.id)}
    </tr>
  `).join('') : `<tr><td colspan="8" class="px-4 py-8 text-center text-xs text-slate-400">${state.income.length ? 'No income entries match your filters.' : 'No income yet — add your first entry using the form above.'}</td></tr>`;
}

// ---------- TAB 3: EXPENSES ----------------------------------------------------------
function renderExpensesTab() {
  const q = ($('exp-search').value || '').toLowerCase();
  const fTier = $('exp-filter-tier').value;
  const fCat = $('exp-filter-category').value;
  const fOwner = $('exp-filter-owner').value;
  const fMonth = $('exp-filter-month').value;

  const filtered = state.expenses.filter(r =>
    (!fTier || r.tier === fTier) &&
    (!fCat || r.category === fCat) &&
    (!fOwner || r.owner === fOwner) &&
    (!fMonth || getMonthKey(r.date) === fMonth) &&
    (!q || (r.item || '').toLowerCase().includes(q) || (r.notes || '').toLowerCase().includes(q))
  );

  const total = filtered.reduce((s, r) => s + Number(r.amount || 0), 0);
  $('expense-summary-cards').innerHTML =
    renderBreakdownCard('By Tier', groupSum(filtered, r => r.tier, r => r.amount), total, 'bg-amber-500') +
    renderBreakdownCard('By Category', groupSum(filtered, r => r.category, r => r.amount), total, 'bg-rose-500') +
    renderBreakdownCard('By Month', groupSum(filtered, r => getMonthKey(r.date), r => r.amount), total, 'bg-slate-600');

  const tierBadge = (t) => {
    if (t === 'Need') return 'bg-emerald-50 text-emerald-700';
    if (t === 'Want') return 'bg-amber-50 text-amber-700';
    return 'bg-rose-50 text-rose-700';
  };

  $('expense-table-body').innerHTML = filtered.length ? filtered.map(r => `
    <tr class="hover:bg-slate-50 transition">
      <td class="px-4 py-3 text-xs text-slate-600 whitespace-nowrap">${escapeHtml(r.date)}</td>
      <td class="px-4 py-3"><span class="px-2 py-0.5 rounded-full text-xs font-medium ${tierBadge(r.tier)}">${escapeHtml(r.tier)}</span></td>
      <td class="px-4 py-3 text-xs font-medium text-slate-700">${escapeHtml(r.category)}</td>
      <td class="px-4 py-3 font-medium text-slate-900">${escapeHtml(r.item)}</td>
      <td class="px-4 py-3 text-xs text-slate-600">${escapeHtml(r.owner)}</td>
      <td class="px-4 py-3 text-xs text-slate-500">${escapeHtml(r.mode || '—')}</td>
      <td class="px-4 py-3 text-right font-semibold text-amber-600 tabular-nums">${formatINR(r.amount)}</td>
      ${updatedCell(r)}
      ${deleteCell('expense', r.id)}
    </tr>
  `).join('') : `<tr><td colspan="9" class="px-4 py-8 text-center text-xs text-slate-400">${state.expenses.length ? 'No expenses match your filters.' : 'No expenses yet — add your first entry using the form above.'}</td></tr>`;
}

// ---------- TAB 4: MARRIAGE EXPENSES ---------------------------------------------------
function renderMarriageTab() {
  const all = state.marriageExpenses;

  // KPI cards (all entries, independent of ledger filters)
  const totalAll = all.reduce((s, r) => s + Number(r.amount || 0), 0);
  const shareDAll = all.reduce((s, r) => s + Number(r.dheerajShare || 0), 0);
  const shareLAll = all.reduce((s, r) => s + Number(r.lasyaShare || 0), 0);
  const paidDAll = all.reduce((s, r) => s + (isDheeraj(r.paidBy) ? Number(r.amount || 0) : 0), 0);
  const paidLAll = all.reduce((s, r) => s + (isLasya(r.paidBy) ? Number(r.amount || 0) : 0), 0);
  const pctDAll = totalAll > 0 ? (shareDAll / totalAll) * 100 : 0;
  const pctLAll = totalAll > 0 ? (shareLAll / totalAll) * 100 : 0;

  const kpiCard = (label, value, sub, colorClass) => `
    <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm">
      <p class="text-xs font-medium text-slate-500 uppercase tracking-wide">${label}</p>
      <p class="mt-2 text-xl font-bold ${colorClass} tabular-nums">${value}</p>
      <p class="mt-1 text-xs text-slate-500">${sub}</p>
    </div>`;

  $('marriage-kpi-cards').innerHTML =
    kpiCard('Total Marriage Expenses', formatMoney(totalAll), `${all.length} ${all.length === 1 ? 'entry' : 'entries'}`, 'text-rose-600') +
    kpiCard('Paid by Dheeraj', formatMoney(paidDAll), 'Out of pocket', 'text-sky-600') +
    kpiCard('Paid by Lasya', formatMoney(paidLAll), 'Out of pocket', 'text-pink-600') +
    kpiCard("Dheeraj's Share", formatMoney(shareDAll), totalAll > 0 ? `${pctDAll.toFixed(1)}% of total` : 'Amount he bears', 'text-sky-700') +
    kpiCard("Lasya's Share", formatMoney(shareLAll), totalAll > 0 ? `${pctLAll.toFixed(1)}% of total` : 'Amount she bears', 'text-pink-700');

  // Settlement summary (all entries): who owes whom
  const settlement = computeMarriageSettlement(all);
  let settlementTitle, settlementText, settlementClasses;
  if (settlement.tone === 'none') {
    settlementTitle = 'Settlement Summary';
    settlementText = 'No marriage expenses logged yet.';
    settlementClasses = 'bg-slate-50 border-slate-200 text-slate-600';
  } else if (settlement.tone === 'lasya-owes') {
    settlementTitle = 'Settlement Pending';
    settlementText = `Lasya owes Dheeraj ${formatMoney(settlement.net)}`;
    settlementClasses = 'bg-amber-50 border-amber-200 text-amber-800';
  } else if (settlement.tone === 'dheeraj-owes') {
    settlementTitle = 'Settlement Pending';
    settlementText = `Dheeraj owes Lasya ${formatMoney(Math.abs(settlement.net))}`;
    settlementClasses = 'bg-amber-50 border-amber-200 text-amber-800';
  } else {
    settlementTitle = 'Settled';
    settlementText = 'All settled — nothing owed either way';
    settlementClasses = 'bg-emerald-50 border-emerald-200 text-emerald-800';
  }

  const personBox = (name, paid, share, accent) => {
    const diff = round2(paid - share);
    const diffText = Math.abs(diff) < 0.01
      ? 'Paid = share'
      : (diff > 0 ? `Paid ${formatMoney(diff)} more than share` : `Paid ${formatMoney(Math.abs(diff))} less than share`);
    return `
      <div class="rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2.5">
        <div class="flex flex-wrap items-center justify-between gap-x-2 gap-y-0.5">
          <span class="text-xs font-semibold ${accent}">${name}</span>
          <span class="text-[11px] text-slate-500">${diffText}</span>
        </div>
        <div class="mt-1.5 flex flex-wrap gap-x-4 gap-y-1 text-xs text-slate-700">
          <span>Paid: <strong class="tabular-nums">${formatMoney(paid)}</strong></span>
          <span>Share: <strong class="tabular-nums">${formatMoney(share)}</strong></span>
        </div>
      </div>`;
  };

  $('marriage-settlement').innerHTML = `
    <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">
      <div class="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
        <div class="flex-1 min-w-0">
          <h3 class="text-sm font-semibold text-slate-900">Settlement Summary (Dheeraj ↔ Lasya)</h3>
          <p class="text-xs text-slate-500 mt-0.5">Compares what each person actually paid against the share they agreed to bear across all marriage expenses.</p>
          <div class="mt-3 grid grid-cols-1 sm:grid-cols-2 gap-3">
            ${personBox('Dheeraj', paidDAll, shareDAll, 'text-sky-700')}
            ${personBox('Lasya', paidLAll, shareLAll, 'text-pink-700')}
          </div>
        </div>
        <div class="shrink-0 lg:w-72 rounded-2xl border px-4 py-4 text-center ${settlementClasses}">
          <p class="text-[11px] font-semibold uppercase tracking-wide opacity-80">${settlementTitle}</p>
          <p class="mt-1 text-base font-bold leading-snug">${settlementText}</p>
        </div>
      </div>
      ${settlement.paidOther > 0.009 ? `<p class="mt-3 text-[11px] text-slate-500">Note: ${formatMoney(settlement.paidOther)} was paid by someone other than Dheeraj or Lasya — it is counted in totals and shares but creates no Dheeraj ↔ Lasya settlement.</p>` : ''}
    </div>`;

  // Filtered views (summary cards + ledger)
  const q = ($('mar-search').value || '').toLowerCase();
  const fSide = $('mar-filter-side').value;
  const fEvent = $('mar-filter-event').value;
  const fType = $('mar-filter-type').value;
  const fPayer = $('mar-filter-payer').value;
  const fMonth = $('mar-filter-month').value;

  const filtered = all.filter(r =>
    (!fSide || r.whoseExpense === fSide) &&
    (!fEvent || r.event === fEvent) &&
    (!fType || r.type === fType) &&
    (!fPayer || r.paidBy === fPayer) &&
    (!fMonth || getMonthKey(r.date) === fMonth) &&
    (!q || [r.description, r.notes, r.event, r.type, r.whoseExpense, r.paidBy].some(v => String(v || '').toLowerCase().includes(q)))
  );

  const total = filtered.reduce((s, r) => s + Number(r.amount || 0), 0);
  $('marriage-summary-cards').innerHTML =
    renderBreakdownCard('By Event', groupSum(filtered, r => r.event, r => r.amount), total, 'bg-violet-500') +
    renderBreakdownCard('By What Expense', groupSum(filtered, r => r.type, r => r.amount), total, 'bg-amber-500') +
    renderBreakdownCard('By Whose Expense', groupSum(filtered, r => r.whoseExpense, r => r.amount), total, 'bg-rose-500') +
    renderBreakdownCard('By Who Paid', groupSum(filtered, r => r.paidBy, r => r.amount), total, 'bg-emerald-500');

  const sideBadge = (s) => isDheeraj(s)
    ? 'bg-sky-50 text-sky-700'
    : isLasya(s) ? 'bg-pink-50 text-pink-700' : 'bg-slate-100 text-slate-700';

  $('marriage-table-body').innerHTML = filtered.length ? filtered.map(r => {
    const amount = Number(r.amount || 0);
    const dShare = Number(r.dheerajShare || 0);
    const lShare = Number(r.lasyaShare || 0);
    const dPct = amount > 0 ? (dShare / amount) * 100 : 0;
    const lPct = amount > 0 ? (lShare / amount) * 100 : 0;
    return `
      <tr class="hover:bg-slate-50 transition align-top">
        <td class="px-4 py-3 text-xs text-slate-600 whitespace-nowrap">${escapeHtml(r.date)}</td>
        <td class="px-4 py-3 whitespace-nowrap"><span class="px-2 py-0.5 rounded-full text-xs font-medium ${sideBadge(r.whoseExpense)}">${escapeHtml(r.whoseExpense || '—')}</span></td>
        <td class="px-4 py-3 whitespace-nowrap"><span class="px-2 py-0.5 rounded-full text-xs font-medium bg-violet-50 text-violet-700">${escapeHtml(r.event || '—')}</span></td>
        <td class="px-4 py-3 text-xs font-medium text-slate-700 whitespace-nowrap">${escapeHtml(r.type || '—')}</td>
        <td class="px-4 py-3 min-w-[180px]">
          <div class="font-medium text-slate-900">${escapeHtml(r.description || '—')}</div>
          ${r.notes ? `<div class="text-xs text-slate-400 mt-0.5">${escapeHtml(r.notes)}</div>` : ''}
        </td>
        <td class="px-4 py-3 text-xs text-slate-600 whitespace-nowrap">${escapeHtml(r.paidBy || '—')}</td>
        <td class="px-4 py-3 text-right font-semibold text-rose-600 tabular-nums whitespace-nowrap">${formatMoney(amount)}</td>
        <td class="px-4 py-3 text-right tabular-nums whitespace-nowrap">
          <div class="text-xs font-semibold text-sky-700">${formatMoney(dShare)}</div>
          <div class="text-[11px] text-slate-400">${dPct.toFixed(1)}%</div>
        </td>
        <td class="px-4 py-3 text-right tabular-nums whitespace-nowrap">
          <div class="text-xs font-semibold text-pink-700">${formatMoney(lShare)}</div>
          <div class="text-[11px] text-slate-400">${lPct.toFixed(1)}%</div>
        </td>
        ${updatedCell(r)}
        ${deleteCell('marriage', r.id)}
      </tr>
    `;
  }).join('') : `<tr><td colspan="11" class="px-4 py-8 text-center text-xs text-slate-400">${all.length ? 'No marriage expenses match your filters.' : 'No marriage expenses yet — add your first wedding expense using the form above.'}</td></tr>`;
}

// ---------- TAB: FUTURE EXPENSE PLANS ---------------------------------------------
// Each plan is a goal node (name, budget, target date). Monthly savings are
// tracked as child nodes inside the plan's `savings` GoalSpec — every node is
// one contribution: a month, an amount, and where it went (cash kept aside via
// 'Savings / Current Account', or an invested vehicle like FD / RD / MF).
const GOAL_CASH_VEHICLE = 'Savings / Current Account';
const planExpandKey = (id) => `plangoal::${id}`;

// Nodes shown for a plan: dated GoalSpec entries when present, otherwise legacy
// SaveSpec items mapped to undated nodes plus any untracked remainder of `saved`.
function planNodesSeed(plan) {
  const goal = parseGoalSpec(plan && plan.savings);
  if (goal.length) return goal;
  const nodes = parseSavingsSpec(plan && plan.savings)
    .map(it => ({ date: '', amount: Number(it.amount) || 0, vehicle: it.vehicle, note: '' }));
  const specTotal = nodes.reduce((s, n) => s + n.amount, 0);
  const saved = Number(plan && plan.saved) || 0;
  const remainder = saved - specTotal;
  if (remainder > 0.009) nodes.push({ date: '', amount: remainder, vehicle: GOAL_CASH_VEHICLE, note: 'Prior savings' });
  return nodes;
}

// Effective saved total: dated nodes win; legacy plans keep their manual `saved`.
function planSavedTotal(plan) {
  const goal = parseGoalSpec(plan && plan.savings);
  if (goal.length) return goal.reduce((s, n) => s + (Number(n.amount) || 0), 0);
  return Number(plan && plan.saved) || 0;
}

function planGoalCommit(plan, nodes) {
  const cleaned = (Array.isArray(nodes) ? nodes : [])
    .map(n => ({
      date: String(n.date || '').trim(),
      amount: Number(n.amount) || 0,
      vehicle: String(n.vehicle || '').trim(),
      note: String(n.note || '').trim()
    }))
    .filter(n => n.amount > 0 && n.vehicle);
  const saved = cleaned.reduce((s, n) => s + n.amount, 0);
  const entry = {
    id: plan.id,
    name: plan.name,
    owner: plan.owner,
    budget: Number(plan.budget) || 0,
    saved,
    targetDate: plan.targetDate || '',
    savings: formatGoalSpec(cleaned),
    monthlySavings: Number(plan.monthlySavings) || 0,
    savingsStart: plan.savingsStart || '',
    notes: plan.notes || ''
  };
  return commitOp(createOp('update', { ledger: 'futurePlans', targetId: plan.id, entry }), 'Goal savings updated');
}

// Base month ('YYYY-MM') savings are assumed to start from: the configured
// savings start month when it is in the future, otherwise the current month
// (elapsed months are already reflected in `saved`).
function planSavingsBaseMonth(plan) {
  const now = new Date();
  const nowKey = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;
  const start = String(plan && plan.savingsStart || '').slice(0, 7);
  return start && start > nowKey ? start : nowKey;
}

function addMonthsToMonthKey(key, months) {
  const [y, m] = String(key).split('-').map(Number);
  const d = new Date(y, (m || 1) - 1 + months, 1);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
}

// Whole months from month-key a to month-key b (b - a).
function planMonthDiff(aKey, bKey) {
  const [ay, am] = String(aKey).split('-').map(Number);
  const [by, bm] = String(bKey).split('-').map(Number);
  return (by - ay) * 12 + (bm - am);
}

// Planned monthly pace: the configured monthly savings, or — when unset — the
// average monthly amount across the plan's dated savings nodes.
function planSavingsPace(plan) {
  const configured = Number(plan && plan.monthlySavings) || 0;
  if (configured > 0) return configured;
  const dated = planNodesSeed(plan).filter(n => /^\d{4}-\d{2}/.test(String(n.date || '')));
  if (!dated.length) return 0;
  const keys = dated.map(n => String(n.date).slice(0, 7)).sort();
  const span = planMonthDiff(keys[0], keys[keys.length - 1]) + 1;
  if (!(span > 0)) return 0;
  const total = dated.reduce((s, n) => s + (Number(n.amount) || 0), 0);
  return total / span;
}

// Forecast for a goal plan: whether it is already funded, and — at the planned
// (or observed) monthly saving pace — when the remaining budget is accumulated.
function planForecast(plan) {
  const budget = Number(plan && plan.budget) || 0;
  const saved = planSavedTotal(plan);
  const remaining = Math.max(0, budget - saved);
  if (!(budget > 0)) return { status: 'no-budget', saved, remaining };
  if (remaining <= 0.009) return { status: 'reached', eta: 'done', saved, remaining };
  const configuredMonthly = Number(plan && plan.monthlySavings) || 0;
  const monthly = configuredMonthly > 0 ? configuredMonthly : planSavingsPace(plan);
  if (!(monthly > 0)) return { status: 'no-pace', saved, remaining };
  const months = Math.max(1, Math.ceil(remaining / monthly));
  const eta = addMonthsToMonthKey(planSavingsBaseMonth(plan), months);
  return {
    status: 'projected',
    eta,
    months,
    monthly,
    source: configuredMonthly > 0 ? 'planned' : 'observed',
    saved,
    remaining,
    targetKey: String(plan && plan.targetDate || '').slice(0, 7)
  };
}

// Compare a forecast's predicted month against the plan's target month.
function planForecastVerdict(forecast) {
  if (!forecast || forecast.status !== 'projected' || !forecast.targetKey) return null;
  const diff = planMonthDiff(forecast.eta, forecast.targetKey); // target - predicted
  if (diff >= 0) return { tone: 'ok', label: diff === 0 ? 'On target' : 'On track' };
  return { tone: 'late', label: `${-diff} mo late` };
}

// Show the projected completion date as a hint — the target date field itself
// stays optional and is never auto-filled.
function updatePlanTargetSuggestion() {
  const budgetEl = $('plan-budget');
  const monthlyEl = $('plan-monthly');
  const hintEl = $('plan-target-hint');
  if (!budgetEl || !monthlyEl || !hintEl) return;
  const editingPlan = state.editingPlanId ? planById(state.editingPlanId) : null;
  const draft = {
    budget: Number(budgetEl.value) || 0,
    saved: editingPlan ? planSavedTotal(editingPlan) : 0,
    savings: editingPlan ? (editingPlan.savings || '') : '',
    monthlySavings: Number(monthlyEl.value) || 0,
    savingsStart: ($('plan-savings-start') || {}).value || '',
    targetDate: ($('plan-target') || {}).value || ''
  };
  const forecast = planForecast(draft);
  if (forecast.status === 'no-budget' || forecast.status === 'no-pace') { hintEl.textContent = ''; return; }
  if (forecast.status === 'reached') {
    hintEl.textContent = 'Already fully funded at this budget.';
    return;
  }
  const verdict = planForecastVerdict(forecast);
  const paceNote = forecast.source === 'observed' ? ' (based on recorded savings)' : '';
  const suffix = verdict ? ` — ${verdict.label.toLowerCase()}` : '';
  hintEl.textContent = `Projected ~${formatMonthLabel(forecast.eta)} at this saving pace${paceNote}${suffix}`;
}

const goalVehicleBadge = (vehicle) => {
  const v = String(vehicle || '');
  const isCash = !v || v === GOAL_CASH_VEHICLE || /cash|savings|current/i.test(v);
  return isCash
    ? '<span class="inline-flex px-2 py-0.5 rounded-full text-[11px] font-medium bg-sky-50 text-sky-700 border border-sky-100">Cash kept aside</span>'
    : `<span class="inline-flex px-2 py-0.5 rounded-full text-[11px] font-medium bg-violet-50 text-violet-700 border border-violet-100">Invested • ${escapeHtml(v)}</span>`;
};

function planVehicleOptions(selected = '') {
  const vehicles = state.lists.savingsVehicles || [];
  const opts = vehicles.map(v =>
    `<option value="${escapeHtml(v)}"${v === selected ? ' selected' : ''}>${escapeHtml(v)}</option>`
  ).join('');
  const extra = selected && !vehicles.includes(selected)
    ? `<option value="${escapeHtml(selected)}" selected>${escapeHtml(selected)}</option>` : '';
  return `${extra}${opts}`;
}

function renderPlanGoalPanel(plan) {
  const budget = Number(plan.budget) || 0;
  const saved = planSavedTotal(plan);
  const remaining = Math.max(0, budget - saved);
  const over = saved - budget;
  const pct = budget > 0 ? Math.min(100, (saved / budget) * 100) : (saved > 0 ? 100 : 0);
  const target = plan.targetDate || '';
  let monthsLeft = null;
  if (target) {
    const [ty, tm] = target.split('-').map(Number);
    const now = new Date();
    monthsLeft = Math.max(0, (ty - now.getFullYear()) * 12 + (tm - (now.getMonth() + 1)));
  }
  const monthlyNeeded = monthsLeft != null && monthsLeft > 0 ? remaining / monthsLeft : remaining;
  const monthlySavings = Number(plan.monthlySavings) || 0;
  const observedPace = monthlySavings > 0 ? 0 : planSavingsPace(plan);
  const forecast = planForecast(plan);
  // Predicted completion vs the target date — on track, or how far past it.
  let forecastHtml = '';
  if (forecast.status === 'reached') {
    forecastHtml = ' • <span class="font-semibold text-emerald-600">Predicted: Reached</span>';
  } else if (forecast.status === 'projected') {
    const verdict = planForecastVerdict(forecast);
    let verdictHtml = '';
    if (verdict) {
      verdictHtml = verdict.tone === 'late'
        ? ` <span class="text-amber-600 font-medium">— ${escapeHtml(verdict.label.toLowerCase())}</span>`
        : ` <span class="text-emerald-600">— ${escapeHtml(verdict.label.toLowerCase())}</span>`;
    }
    forecastHtml = ` • <span class="font-semibold text-violet-700">Predicted ${escapeHtml(formatMonthLabel(forecast.eta))}</span>${verdictHtml}`;
  }
  const nodes = planNodesSeed(plan);
  const nodeTotal = nodes.reduce((s, n) => s + (Number(n.amount) || 0), 0);
  const editing = state.editingPlanNode && state.editingPlanNode.planId === plan.id ? state.editingPlanNode.index : -1;
  const pid = escapeHtml(plan.id);

  const nodeRows = nodes.length ? nodes.map((n, i) => {
    const isEditing = i === editing;
    if (isEditing) {
      return `
        <tr class="bg-violet-50/50">
          <td class="px-2 py-1.5"><input type="month" data-f="date" value="${escapeHtml(n.date || '')}" class="w-32 rounded border border-slate-300 px-1.5 py-1 text-[11px] outline-none focus:ring-1 focus:ring-violet-400" /></td>
          <td class="px-2 py-1.5"><input type="number" min="0" step="0.01" data-f="amount" value="${n.amount || ''}" class="w-28 rounded border border-slate-300 px-1.5 py-1 text-[11px] tabular-nums text-right outline-none focus:ring-1 focus:ring-violet-400" /></td>
          <td class="px-2 py-1.5"><select data-f="vehicle" class="rounded border border-slate-300 px-1.5 py-1 text-[11px] bg-white outline-none">${planVehicleOptions(n.vehicle)}</select></td>
          <td class="px-2 py-1.5"><input type="text" data-f="note" value="${escapeHtml(n.note || '')}" placeholder="Note" class="w-full min-w-[100px] rounded border border-slate-300 px-1.5 py-1 text-[11px] outline-none focus:ring-1 focus:ring-violet-400" /></td>
          <td class="px-2 py-1.5 text-right whitespace-nowrap">
            <button type="button" data-action="plan-node-save" data-plan="${pid}" data-index="${i}" class="px-2 py-0.5 rounded-md text-[11px] font-semibold bg-violet-600 text-white hover:bg-violet-700">Save</button>
            <button type="button" data-action="plan-node-cancel" class="px-2 py-0.5 rounded-md text-[11px] font-semibold text-slate-500 hover:bg-slate-100">Cancel</button>
          </td>
        </tr>`;
    }
    return `
      <tr class="hover:bg-slate-50/70 transition">
        <td class="px-2 py-1.5 text-[11px] text-slate-600 whitespace-nowrap">${n.date ? escapeHtml(formatMonthLabel(n.date)) : '<span class="text-slate-400">Undated</span>'}</td>
        <td class="px-2 py-1.5 text-right tabular-nums text-[11px] font-semibold text-slate-900 whitespace-nowrap">${formatINR(n.amount)}</td>
        <td class="px-2 py-1.5 whitespace-nowrap">${goalVehicleBadge(n.vehicle)}</td>
        <td class="px-2 py-1.5 text-[11px] text-slate-500">${escapeHtml(n.note || '—')}</td>
        <td class="px-2 py-1.5 text-right whitespace-nowrap">
          <button type="button" data-action="plan-node-edit" data-plan="${pid}" data-index="${i}" title="Edit saving" class="inline-flex items-center justify-center w-6 h-6 rounded-md text-slate-400 hover:text-indigo-600 hover:bg-indigo-50 transition">
            <svg class="w-3.5 h-3.5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24" aria-hidden="true"><path stroke-linecap="round" stroke-linejoin="round" d="M11 5H6a2 2 0 00-2 2v11a2 2 0 002 2h11a2 2 0 002-2v-5m-1.414-9.414a2 2 0 112.828 2.828L11.828 15H9v-2.828l8.586-8.586z" /></svg>
          </button>
          <button type="button" data-action="plan-node-delete" data-plan="${pid}" data-index="${i}" title="Delete saving" class="inline-flex items-center justify-center w-6 h-6 rounded-md text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition">
            <svg class="w-3.5 h-3.5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24" aria-hidden="true"><path stroke-linecap="round" stroke-linejoin="round" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6m1-10V4a1 1 0 00-1-1h-4a1 1 0 00-1 1v3M4 7h16" /></svg>
          </button>
        </td>
      </tr>`;
  }).join('') : `<tr><td colspan="5" class="px-2 py-3 text-center text-[11px] text-slate-400">No savings recorded yet — add the first monthly contribution below.</td></tr>`;

  return `
    <div class="rounded-lg border border-slate-200 bg-white overflow-hidden shadow-sm">
      <div class="px-2.5 py-1.5 bg-violet-50/60 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 text-[10px] text-slate-500">
        <span class="font-semibold text-slate-700 whitespace-nowrap">${escapeHtml(plan.name || 'Goal')} — savings nodes</span>
        <span class="whitespace-nowrap">
          Budget ${formatINR(budget)} • Saved ${formatINR(saved)} •
          <span class="font-semibold ${remaining > 0 ? 'text-amber-600' : 'text-emerald-600'}">${remaining > 0 ? `Yet to save ${formatINR(remaining)}` : (over > 0.009 ? `Over by ${formatINR(over)}` : 'Fully funded')}</span>
          ${monthlySavings > 0 ? ` • Saving ${formatINR(monthlySavings)}/mo` : (observedPace > 0 ? ` • ~${formatINR(Math.round(observedPace))}/mo observed` : '')}
          ${plan.savingsStart ? ` • From ${escapeHtml(formatMonthLabel(String(plan.savingsStart).slice(0, 7)))}` : ''}
          ${target ? ` • Target ${escapeHtml(formatMonthLabel(target))}` : ''}
          ${forecastHtml}
          ${monthlyNeeded > 0 && remaining > 0 ? ` • ~${formatINR(Math.ceil(monthlyNeeded))}/mo needed` : ''}
        </span>
      </div>
      <div class="overflow-x-auto">
        <table class="w-full text-left text-[11px]">
          <thead class="bg-slate-50 text-[10px] font-semibold text-slate-500 uppercase tracking-wide border-b border-slate-200">
            <tr>
              <th class="px-2 py-1.5 whitespace-nowrap">Month</th>
              <th class="px-2 py-1.5 text-right whitespace-nowrap">Amount</th>
              <th class="px-2 py-1.5 whitespace-nowrap">Where</th>
              <th class="px-2 py-1.5 whitespace-nowrap">Note</th>
              <th class="px-2 py-1.5 text-right whitespace-nowrap">Actions</th>
            </tr>
          </thead>
          <tbody class="divide-y divide-slate-100">${nodeRows}</tbody>
          <tfoot class="bg-slate-50 border-t border-slate-200">
            <tr>
              <td colspan="5" class="px-2 py-2">
                <div class="flex flex-wrap items-center gap-1.5">
                  <span class="text-[10px] font-semibold text-slate-500 uppercase tracking-wide mr-1">Add monthly saving</span>
                  <input type="month" data-add="date" class="rounded border border-slate-300 px-1.5 py-1 text-[11px] outline-none focus:ring-1 focus:ring-violet-400" />
                  <input type="number" min="0" step="0.01" data-add="amount" placeholder="Amount ₹" class="w-28 rounded border border-slate-300 px-1.5 py-1 text-[11px] tabular-nums text-right outline-none focus:ring-1 focus:ring-violet-400" />
                  <select data-add="vehicle" class="rounded border border-slate-300 px-1.5 py-1 text-[11px] bg-white outline-none">${planVehicleOptions(GOAL_CASH_VEHICLE)}</select>
                  <input type="text" data-add="note" placeholder="Note (optional)" class="w-36 rounded border border-slate-300 px-1.5 py-1 text-[11px] outline-none focus:ring-1 focus:ring-violet-400" />
                  <button type="button" data-action="plan-node-add" data-plan="${pid}" class="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-[11px] font-semibold text-violet-600 hover:text-violet-800 hover:bg-violet-50 border border-violet-200 transition">
                    <span aria-hidden="true">+</span><span>Add</span>
                  </button>
                  <span class="text-[10px] text-slate-400">Default vehicle “${escapeHtml(GOAL_CASH_VEHICLE)}” = cash kept aside.</span>
                </div>
              </td>
            </tr>
          </tfoot>
        </table>
      </div>
      <div class="px-2.5 py-1.5 bg-slate-50 border-t border-slate-200 text-[10px] text-slate-400 tabular-nums">
        ${nodes.length} node${nodes.length === 1 ? '' : 's'} • ${formatINR(nodeTotal)} itemised${nodeTotal !== saved ? ` • plan saved total ${formatINR(saved)}` : ''}
      </div>
    </div>`;
}

function planById(id) { return (state.futurePlans || []).find(r => r.id === id) || null; }

function readPlanNodeDraft(row) {
  const val = (f) => { const el = row && row.querySelector(`[data-f="${f}"]`); return el ? el.value : ''; };
  return { date: val('date'), amount: Number(val('amount')) || 0, vehicle: val('vehicle'), note: val('note') };
}

function addPlanNode(planId, actionEl) {
  const plan = planById(planId);
  if (!plan) return;
  const panel = actionEl && actionEl.closest('td');
  const row = panel && panel.parentElement;
  const draft = { date: '', amount: 0, vehicle: GOAL_CASH_VEHICLE, note: '' };
  if (row) {
    const g = (f) => { const el = row.querySelector(`[data-add="${f}"]`); return el ? el.value : ''; };
    draft.date = g('date');
    draft.amount = Number(g('amount')) || 0;
    draft.vehicle = g('vehicle') || GOAL_CASH_VEHICLE;
    draft.note = g('note');
  }
  if (!(draft.amount > 0)) { showToast('Enter an amount for the monthly saving.', 'warning'); return; }
  const nodes = planNodesSeed(plan);
  nodes.push(draft);
  const res = planGoalCommit(plan, nodes);
  if (res && res.applied) { state.editingPlanNode = null; renderFuturePlansTab(); }
}

function savePlanNodeEdit(planId, index, actionEl) {
  const plan = planById(planId);
  if (!plan) return;
  const tr = actionEl && actionEl.closest('tr');
  const draft = tr ? readPlanNodeDraft(tr) : null;
  if (!draft || !(draft.amount > 0)) { showToast('Enter a valid amount for the saving.', 'warning'); return; }
  const nodes = planNodesSeed(plan);
  if (index < 0 || index >= nodes.length) return;
  nodes[index] = draft;
  const res = planGoalCommit(plan, nodes);
  if (res && res.applied) { state.editingPlanNode = null; renderFuturePlansTab(); }
}

function requestDeletePlanNode(planId, index) {
  const plan = planById(planId);
  const nodes = plan ? planNodesSeed(plan) : [];
  const node = nodes[index];
  if (!plan || !node) return;
  state.pendingDelete = { kind: 'planNode', planId, index, plan, node };
  const textEl = $('delete-modal-text');
  const noteEl = $('delete-modal-note');
  if (textEl) textEl.textContent = `This will remove the ${node.date ? formatMonthLabel(node.date) + ' ' : ''}saving of ${formatINR(node.amount)} (${node.vehicle || 'vehicle'}) from "${plan.name || 'Goal'}".`;
  if (noteEl) noteEl.textContent = state.connected
    ? 'This update will be committed to the Excel workbook on GitHub and recorded in the Audit Log.'
    : state.localDiskSync
      ? 'This update will be saved directly to data/wealth-tracker.xlsx and recorded in the Audit Log.'
      : 'Saving in this browser — data/wealth-tracker.xlsx is not updated. Use Connect GitHub for automatic commits.';
  const modal = $('delete-modal');
  if (!modal) return;
  modal.classList.remove('hidden');
  modal.classList.add('flex');
  const confirmBtn = $('btn-confirm-delete');
  if (confirmBtn) setTimeout(() => { try { confirmBtn.focus(); } catch { /* ignore */ } }, 20);
}

function resetPlanForm() {
  const form = $('form-plan');
  if (form) form.reset();
  const hintEl = $('plan-target-hint');
  if (hintEl) hintEl.textContent = '';
  state.editingPlanId = null;
  state.editingPlanNode = null;
  const cancelBtn = $('plan-cancel-edit');
  if (cancelBtn) cancelBtn.classList.add('hidden');
  const submitBtn = $('plan-submit-btn');
  if (submitBtn) submitBtn.textContent = '+ Add Future Plan';
}

function startPlanEdit(id) {
  const plan = (state.futurePlans || []).find(r => r.id === id);
  if (!plan) return;
  state.editingPlanId = id;
  state.editingPlanNode = null;
  $('plan-name').value = plan.name || '';
  $('plan-owner').value = plan.owner || '';
  $('plan-budget').value = plan.budget || '';
  $('plan-monthly').value = plan.monthlySavings || '';
  $('plan-savings-start').value = (plan.savingsStart || '').slice(0, 7);
  $('plan-target').value = plan.targetDate || '';
  $('plan-notes').value = plan.notes || '';
  const cancelBtn = $('plan-cancel-edit');
  if (cancelBtn) cancelBtn.classList.remove('hidden');
  const submitBtn = $('plan-submit-btn');
  if (submitBtn) submitBtn.textContent = 'Save Changes';
  const form = $('form-plan');
  if (form) form.scrollIntoView({ behavior: 'smooth', block: 'start' });
  updatePlanTargetSuggestion();
}

function cancelPlanEdit() {
  resetPlanForm();
  renderFuturePlansTab();
}

function renderFuturePlansTab() {
  const all = state.futurePlans || [];
  const savedOf = (r) => planSavedTotal(r);
  const totalBudget = all.reduce((s, r) => s + (Number(r.budget) || 0), 0);
  const totalSaved = all.reduce((s, r) => s + savedOf(r), 0);
  const remaining = Math.max(0, totalBudget - totalSaved);
  const fundedPct = totalBudget > 0 ? (totalSaved / totalBudget) * 100 : 0;
  const overFunded = all.filter(r => savedOf(r) > (Number(r.budget) || 0) && (Number(r.budget) || 0) > 0).length;

  const kpiCard = (label, value, sub, colorClass) => `
    <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm">
      <p class="text-xs font-medium text-slate-500 uppercase tracking-wide">${label}</p>
      <p class="mt-2 text-xl font-bold ${colorClass} tabular-nums">${value}</p>
      <p class="mt-1 text-xs text-slate-500">${sub}</p>
    </div>`;

  $('plan-kpi-cards').innerHTML =
    kpiCard('Total Planned Budget', formatINR(totalBudget), `${all.length} plan${all.length === 1 ? '' : 's'}`, 'text-slate-900') +
    kpiCard('Total Saved', formatINR(totalSaved), `${fundedPct.toFixed(1)}% of planned budget`, 'text-emerald-600') +
    kpiCard('Still Needed', formatINR(remaining), overFunded ? `${overFunded} plan${overFunded === 1 ? '' : 's'} over-funded` : 'Across all plans', 'text-amber-600') +
    kpiCard('Funded', `${fundedPct.toFixed(1)}%`, totalSaved >= totalBudget && totalBudget > 0 ? 'Fully funded' : 'Of total budget', fundedPct >= 100 ? 'text-emerald-600' : 'text-violet-600');

  // How the saved money is parked — summed across all plans by vehicle.
  const viaMap = {};
  let specTotal = 0;
  all.forEach(r => {
    planNodesSeed(r).forEach(n => {
      if (!n.vehicle) return;
      viaMap[n.vehicle] = (viaMap[n.vehicle] || 0) + (Number(n.amount) || 0);
      specTotal += Number(n.amount) || 0;
    });
  });
  const untracked = Math.max(0, totalSaved - specTotal);
  $('plan-vehicle-summary').innerHTML =
    renderBreakdownCard('Saved Via — by Vehicle', viaMap, specTotal, 'bg-violet-500') +
    `<div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm">
      <h4 class="text-xs font-semibold text-slate-500 uppercase tracking-wide mb-2">Coverage</h4>
      <p class="text-xs text-slate-600">${specTotal > 0 ? `${formatINR(specTotal)} of ${formatINR(totalSaved)} saved is itemised below.` : 'No savings breakdown added yet — use “How is it saved?” in the form.'}</p>
      ${untracked > 0.009 ? `<p class="mt-1.5 text-[11px] text-amber-600">${formatINR(untracked)} saved is not itemised in any vehicle.</p>` : ''}
    </div>`;

  // Filtered ledger
  const q = ($('plan-search') ? $('plan-search').value : '').toLowerCase();
  const fOwner = $('plan-filter-owner') ? $('plan-filter-owner').value : '';
  const filtered = all.filter(r =>
    (!fOwner || r.owner === fOwner) &&
    (!q || [r.name, r.notes, r.owner].some(v => String(v || '').toLowerCase().includes(q)) ||
      planNodesSeed(r).some(n => String(n.vehicle || '').toLowerCase().includes(q) || String(n.note || '').toLowerCase().includes(q)))
  );

  $('plan-table-body').innerHTML = filtered.length ? filtered.map(r => {
    const budget = Number(r.budget) || 0;
    const saved = savedOf(r);
    const pct = budget > 0 ? Math.min(100, (saved / budget) * 100) : (saved > 0 ? 100 : 0);
    const remainingRow = Math.max(0, budget - saved);
    const nodes = planNodesSeed(r);
    const nodeSum = nodes.reduce((s, n) => s + (Number(n.amount) || 0), 0);
    const cashTotal = nodes.filter(n => !n.vehicle || n.vehicle === GOAL_CASH_VEHICLE || /cash|savings|current/i.test(n.vehicle))
      .reduce((s, n) => s + (Number(n.amount) || 0), 0);
    const invTotal = nodeSum - cashTotal;
    const savingsHtml = nodes.length
      ? `<div class="flex flex-wrap gap-1">
          <span class="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-medium bg-sky-50 text-sky-700 border border-sky-100">Cash ${formatINR(cashTotal)}</span>
          ${invTotal > 0.009 ? `<span class="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-medium bg-violet-50 text-violet-700 border border-violet-100">Invested ${formatINR(invTotal)}</span>` : ''}
          <span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-medium bg-slate-100 text-slate-600">${nodes.length} node${nodes.length === 1 ? '' : 's'}</span>
        </div>`
      : '<span class="text-xs text-slate-400">—</span>';
    const expandKey = planExpandKey(r.id);
    const expanded = state.expandedPortfolios.has(expandKey);
    const chevron = `<button type="button" data-action="toggle-portfolio" data-key="${escapeHtml(expandKey)}" aria-expanded="${expanded}" aria-label="${expanded ? 'Collapse' : 'Expand'} ${escapeHtml(r.name || 'goal')} savings" title="${expanded ? 'Collapse' : 'Expand'} savings nodes" class="inline-flex items-center justify-center w-5 h-5 rounded text-violet-600 hover:bg-violet-50 transition shrink-0"><svg class="w-3.5 h-3.5 transition-transform ${expanded ? 'rotate-90' : ''}" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24" aria-hidden="true"><path stroke-linecap="round" stroke-linejoin="round" d="M9 5l7 7-7 7" /></svg></button>`;
    const barColor = saved >= budget && budget > 0 ? 'bg-emerald-500' : 'bg-violet-500';
    const forecast = planForecast(r);
    let predictedCell = '<span class="text-slate-400">—</span>';
    if (forecast.status === 'reached') {
      predictedCell = `<div class="text-xs font-semibold text-emerald-600">Reached</div><div class="text-[10px] text-emerald-600">Fully funded</div>`;
    } else if (forecast.status === 'projected') {
      const verdict = planForecastVerdict(forecast);
      const paceLabel = `${formatINR(Math.round(forecast.monthly))}/mo${forecast.source === 'observed' ? ' avg' : ''}`;
      const badge = verdict
        ? `<div class="text-[10px] font-medium ${verdict.tone === 'late' ? 'text-amber-600' : 'text-emerald-600'}">${escapeHtml(verdict.label)}</div>`
        : `<div class="text-[10px] text-slate-400">${escapeHtml(paceLabel)}</div>`;
      const title = `Predicted at ${paceLabel}: ${formatINR(forecast.remaining)} more over ${forecast.months} month${forecast.months === 1 ? '' : 's'}`;
      predictedCell = `<div class="text-xs font-semibold text-violet-700" title="${escapeHtml(title)}">${escapeHtml(formatMonthLabel(forecast.eta))}</div>${badge}`;
    } else if (forecast.status === 'no-pace') {
      predictedCell = '<span class="text-slate-400">—</span><div class="text-[10px] text-slate-400">Set monthly saving</div>';
    }
    const targetCell = r.targetDate ? escapeHtml(formatMonthLabel(r.targetDate)) : '<span class="text-slate-400">—</span>';
    return `
      <tr class="hover:bg-slate-50 transition align-top ${expanded ? 'bg-violet-50/30' : ''}">
        <td class="px-4 py-3">
          <div class="flex items-center gap-1">
            ${chevron}
            <div class="min-w-0">
              <div class="font-medium text-slate-900">${escapeHtml(r.name || '—')}</div>
              ${r.notes ? `<div class="text-xs text-slate-400 mt-0.5">${escapeHtml(r.notes)}</div>` : ''}
            </div>
          </div>
        </td>
        <td class="px-4 py-3 whitespace-nowrap"><span class="px-2 py-0.5 rounded-full text-xs font-medium bg-slate-100 text-slate-700">${escapeHtml(r.owner || '—')}</span></td>
        <td class="px-4 py-3 text-right font-semibold text-slate-900 tabular-nums whitespace-nowrap">${budget > 0 ? formatINR(budget) : '—'}</td>
        <td class="px-4 py-3 text-right font-semibold text-emerald-600 tabular-nums whitespace-nowrap">${formatINR(saved)}</td>
        <td class="px-4 py-3 min-w-[140px]">
          <div class="flex items-center gap-2">
            <div class="flex-1 h-2 rounded-full bg-slate-100 overflow-hidden">
              <div class="h-full ${barColor} rounded-full transition-all" style="width:${pct}%"></div>
            </div>
            <span class="text-[11px] font-semibold text-slate-600 tabular-nums whitespace-nowrap">${pct.toFixed(0)}%</span>
          </div>
          <div class="text-[11px] text-slate-400 mt-0.5 tabular-nums">${remainingRow > 0 ? `${formatINR(remainingRow)} yet to save` : 'Fully funded'}</div>
        </td>
        <td class="px-4 py-3 text-xs text-slate-600 whitespace-nowrap">${targetCell}</td>
        <td class="px-4 py-3 text-xs text-slate-600 whitespace-nowrap">${predictedCell}</td>
        <td class="px-4 py-3 min-w-[200px]">${savingsHtml}</td>
        ${updatedCell(r)}
        ${actionsCell('futurePlan', r.id, { editable: true })}
      </tr>
      ${expanded ? `<tr class="bg-violet-50/20"><td colspan="10" class="px-4 pb-3 pt-1">${renderPlanGoalPanel(r)}</td></tr>` : ''}
    `;
  }).join('') : `<tr><td colspan="10" class="px-4 py-8 text-center text-xs text-slate-400">${all.length ? 'No plans match your filters.' : 'No future expense plans yet — add your first plan using the form above.'}</td></tr>`;
}

// ---------- TAB: FIRE / RETIREMENT -------------------------------------------------
function readFireInputs() {
  return {
    monthlyExpense: Number($('fire-expense') && $('fire-expense').value) || 0,
    inflationPct: Number($('fire-inflation') && $('fire-inflation').value) || 0,
    retirementYear: Number($('fire-retire-year') && $('fire-retire-year').value) || new Date().getFullYear(),
    endYear: Number($('fire-end-year') && $('fire-end-year').value) || 0,
    otherMonthlyIncome: Number($('fire-other-income') && $('fire-other-income').value) || 0,
    preRetPct: Number($('fire-pre-ret') && $('fire-pre-ret').value) || 0,
    postRetPct: Number($('fire-post-ret') && $('fire-post-ret').value) || 0,
    currentYear: new Date().getFullYear()
  };
}

const FIRE_CALC_VERSION = 3;

function loadFirePlan() {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.firePlan);
    let parsed = raw ? JSON.parse(raw) : null;
    if (!parsed || typeof parsed !== 'object') return null;
    // Older builds used an annual end-of-year formula that underfunded the
    // monthly SWP schedule. Recompute legacy FIRE-tab targets once so Overview
    // and CorpusIQ do not keep displaying the old insufficient number.
    if (parsed.calcVersion !== FIRE_CALC_VERSION && parsed.sipSource !== 'corpusiq' && parsed.monthlyExpense !== undefined) {
      const plan = computeFirePlan({ ...parsed, currentYear: parsed.currentYear || new Date().getFullYear() });
      if (plan.corpusNeeded > 0) {
        parsed = { ...parsed, ...plan, calcVersion: FIRE_CALC_VERSION };
        try { localStorage.setItem(STORAGE_KEYS.firePlan, JSON.stringify(parsed)); } catch { /* storage full/blocked */ }
      }
    }
    return parsed;
  } catch { return null; }
}

function saveFirePlan() {
  const inputs = readFireInputs();
  const plan = computeFirePlan(inputs);
  if (!(plan.corpusNeeded > 0)) { showToast('Enter a monthly expense and valid years first.', 'error'); return; }
  const payload = { ...inputs, ...plan, calcVersion: FIRE_CALC_VERSION, savedAt: new Date().toISOString() };
  try { localStorage.setItem(STORAGE_KEYS.firePlan, JSON.stringify(payload)); } catch { /* storage full/blocked */ }
  renderFireTab();
  showToast(`FIRE target set: ${formatINRCr(plan.corpusNeeded)} needed at ${plan.retirementYear}.`, 'success');
}

function fireInputsMatchSaved(saved) {
  if (!saved) return false;
  const cur = readFireInputs();
  const plan = computeFirePlan(cur);
  return ['monthlyExpense', 'inflationPct', 'retirementYear', 'endYear', 'otherMonthlyIncome', 'preRetPct', 'postRetPct']
    .every(k => Math.abs((Number(cur[k]) || 0) - (Number(saved[k]) || 0)) < 0.0001) &&
    Math.abs((Number(saved.corpusNeeded) || 0) - plan.corpusNeeded) < 1;
}

let fireInputsRestored = false;

function restoreFireInputsFromSaved() {
  if (fireInputsRestored) return;
  const saved = loadFirePlan();
  if (!saved) return;
  fireInputsRestored = true;
  const map = {
    'fire-expense': 'monthlyExpense', 'fire-inflation': 'inflationPct',
    'fire-retire-year': 'retirementYear', 'fire-end-year': 'endYear',
    'fire-other-income': 'otherMonthlyIncome', 'fire-pre-ret': 'preRetPct',
    'fire-post-ret': 'postRetPct'
  };
  for (const [id, key] of Object.entries(map)) {
    const el = $(id);
    if (el && saved[key] !== undefined && saved[key] !== null) el.value = saved[key];
  }
}

function renderFireTab() {
  restoreFireInputsFromSaved();
  const inputs = readFireInputs();
  const plan = computeFirePlan(inputs);
  const saved = loadFirePlan();
  const currentCorpus = computeOverview(state).portfolioValue;
  const gap = plan.corpusNeeded - currentCorpus;

  const retireLabel = $('fire-retire-label');
  if (retireLabel) retireLabel.textContent = String(plan.retirementYear);

  const kpiCard = (label, value, sub, colorClass) => `
    <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm">
      <p class="text-xs font-medium text-slate-500 uppercase tracking-wide">${label}</p>
      <p class="mt-2 text-xl font-bold ${colorClass} tabular-nums">${value}</p>
      <p class="mt-1 text-xs text-slate-500">${sub}</p>
    </div>`;

  $('fire-kpi-cards').innerHTML =
    kpiCard('FIRE Corpus Needed', formatINRCr(plan.corpusNeeded), `At ${plan.retirementYear} • ${plan.retirementYears} yrs of SWP`, 'text-emerald-600') +
    kpiCard('Monthly Expense Then', formatINR(plan.netMonthlyAtRetire), `${formatINR(inputs.monthlyExpense)}/mo today • ${plan.inflationPct}% inflation`, 'text-slate-900') +
    kpiCard('Monthly SIP Needed', formatINR(plan.sipNeeded), `Starting today • grows ${plan.inflationPct}%/yr • ${plan.preRetPct}% return`, 'text-indigo-600') +
    kpiCard('Corpus Gap', formatINRCr(Math.max(0, gap)), `Current corpus ${formatINRCr(currentCorpus)}`, gap <= 0 ? 'text-emerald-600' : 'text-amber-600');

  const fireSwpNote = $('fire-swp-rate-note');
  if (fireSwpNote) {
    fireSwpNote.textContent = plan.corpusNeeded > 0
      ? `Starting corpus at ${plan.retirementYear}: ${formatINRCr(plan.corpusNeeded)}. Corpus Left (End) can exceed the starting corpus in early years when the SWP return (${plan.postRetPct}%/yr) is above inflation (${plan.inflationPct}%/yr), then falls to ₹0 by ${plan.endYear}.`
      : '';
  }

  $('fire-swp-body').innerHTML = plan.swpSchedule.length ? plan.swpSchedule.map(row => {
    const expenseThatYear = inputs.monthlyExpense * Math.pow(1 + plan.inflationPct / 100, plan.yearsToRetire + (row.year - plan.retirementYear));
    return `
      <tr class="hover:bg-slate-50 transition">
        <td class="px-4 py-2.5 text-xs font-medium text-slate-700 whitespace-nowrap">${row.year}</td>
        <td class="px-4 py-2.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap">${formatINR(row.corpusStart)}</td>
        <td class="px-4 py-2.5 text-right text-xs font-semibold text-emerald-700 tabular-nums whitespace-nowrap">${formatINR(row.monthly)}</td>
        <td class="px-4 py-2.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap">${formatINR(row.annual)}</td>
        <td class="px-4 py-2.5 text-right text-xs text-slate-500 tabular-nums whitespace-nowrap">${formatINR(expenseThatYear)}</td>
        <td class="px-4 py-2.5 text-right text-xs font-semibold ${row.corpusLeft < 0 ? 'text-rose-600' : 'text-slate-700'} tabular-nums whitespace-nowrap">${formatINR(row.corpusLeft)}</td>
      </tr>`;
  }).join('') : '<tr><td colspan="6" class="px-4 py-8 text-center text-xs text-slate-400">Enter a retirement year after the current year to see the SWP schedule.</td></tr>';

  const note = $('fire-saved-note');
  if (note) {
    if (saved && saved.corpusNeeded > 0) {
      note.innerHTML = fireInputsMatchSaved(saved)
        ? `Saved FIRE target: <strong>${formatINRCr(saved.corpusNeeded)}</strong> needed at ${saved.retirementYear} (saved ${formatDateTime(saved.savedAt)}). It shows on the Overview tab.`
        : `A different FIRE target is saved (<strong>${formatINRCr(saved.corpusNeeded)}</strong> at ${saved.retirementYear}). Current inputs compute <strong>${formatINRCr(plan.corpusNeeded)}</strong> — click “Set as FIRE Target” to update.`;
    } else {
      note.textContent = 'No FIRE target saved yet — click “Set as FIRE Target” to pin this number to the Overview tab.';
    }
  }
}

// ---------- TAB: CORPUSIQ PROJECTION & FIRE ------------------------------------
const CQ_SIP_KEYS = ['mf', 'fd', 'ppf', 'gold', 'reit'];
const CQ_ASSET_META = {
  mf: { label: 'Mutual Funds', color: '#6366f1' },
  fd: { label: 'Fixed Deposits', color: '#0ea5e9' },
  ppf: { label: 'PPF', color: '#10b981' },
  gold: { label: 'Gold', color: '#f59e0b' },
  reit: { label: 'REITs', color: '#f43f5e' }
};
const numOr = (v, fb) => (Number.isFinite(Number(v)) && v !== '' && v !== null && v !== undefined ? Number(v) : fb);

function corpusIqDefaults() {
  return {
    planVersion: 3,
    sip: { mf: 70000, fd: 10000, ppf: 8000, gold: 6000, reit: 6000 },
    sipStepUpEnabled: true, sipStepUpPct: 6,
    stepUpPct: 6, horizonYears: 25, inflationPct: 6,
    mfAnnualRate: null, // null -> derived from mfCategories blend
    goldAnnualRate: 9.5, reitAnnualRate: 9.0,
    withdrawalMode: 'pro-rata',
    sizingMode: 'auto', // auto -> FIRE target when a saved build return exists, else sleeve-path exact
    ppf: { mode: 'linear', start: 7.1, floor: 4.5, bps: 10 },
    fd: { mode: 'step3', termYears: 3, start: 6.75, floor: 4.0, bps: 12, taxSlab: 30 },
    mfCategories: DEFAULT_CORPUSIQ_MF_CATEGORIES.map(c => ({ ...c })),
    chartMode: 'nominal',
    fire: {
      monthlyExpense: 50000, retirementYear: 2050, endYear: 2090,
      otherMonthlyIncome: 0, postRetPct: 8.5, avgBuildReturnPct: null, importedSavedAt: null
    }
  };
}

// Always return categories in the canonical order so user-edited expected
// CAGRs survive reloads while weights are supplied by the suggested tier.
function corpusIqMfCategories(raw) {
  const saved = Array.isArray(raw) ? raw : [];
  return DEFAULT_CORPUSIQ_MF_CATEGORIES.map(def => {
    const hit = saved.find(c => c && (c.id ? c.id === def.id : c.name === def.name));
    const cagr = hit && Number.isFinite(Number(hit.cagr)) ? Math.max(0, Number(hit.cagr)) : def.cagr;
    return { ...def, cagr };
  });
}

function loadCorpusIqSettings() {
  const saved = readJson(STORAGE_KEYS.corpusiq, null) || {};
  const d = corpusIqDefaults();
  const merged = {
    ...d, ...saved,
    sip: { ...d.sip, ...(saved.sip || {}) },
    ppf: { ...d.ppf, ...(saved.ppf || {}) },
    fd: { ...d.fd, ...(saved.fd || {}) },
    fire: { ...d.fire, ...(saved.fire || {}) },
    mfCategories: corpusIqMfCategories(saved.mfCategories)
  };
  // One-time migrations:
  // v2 -> old saves defaulted FD to a linear glide; plan now assumes 3-year FDs.
  if (!(Number(saved.planVersion) >= 2)) {
    merged.planVersion = 2;
    merged.fd = { ...merged.fd, mode: 'step3' };
    if (!saved.withdrawalMode) merged.withdrawalMode = 'pro-rata';
  }
  // v3 -> FDs are lump-sum 3- or 5-year term deposits (not monthly SIPs).
  if (!(Number(saved.planVersion) >= 3)) {
    const term = merged.fd.mode === 'step5' ? 5 : 3;
    merged.fd = { ...merged.fd, mode: term === 5 ? 'step5' : 'step3', termYears: term };
  }
  const fdTerm = Number(merged.fd.termYears) === 5 || merged.fd.mode === 'step5' ? 5 : 3;
  merged.fd = { ...merged.fd, mode: fdTerm === 5 ? 'step5' : 'step3', termYears: fdTerm };
  merged.planVersion = 3;
  return merged;
}

function saveCorpusIqSettings(patch = {}) {
  const cur = loadCorpusIqSettings();
  const next = { ...cur, ...patch, planVersion: 3 };
  for (const k of ['sip', 'ppf', 'fire']) next[k] = { ...cur[k], ...(patch[k] || {}) };
  const patchFd = patch.fd || {};
  const nextFd = { ...cur.fd, ...patchFd };
  let fdTerm;
  if (patchFd.mode === 'step5') fdTerm = 5;
  else if (patchFd.mode === 'step3') fdTerm = 3;
  else fdTerm = Number(nextFd.termYears) === 5 || nextFd.mode === 'step5' ? 5 : 3;
  next.fd = { ...nextFd, mode: fdTerm === 5 ? 'step5' : 'step3', termYears: fdTerm };
  writeJson(STORAGE_KEYS.corpusiq, next);
  return next;
}

function corpusIqBlendedCagr(s) {
  return s.mfAnnualRate != null && Number(s.mfAnnualRate) > 0
    ? Number(s.mfAnnualRate)
    : corpusIqMfCagr(s.mfCategories);
}

function corpusIqTargetAvg(s) {
  const v = Number(s.fire && s.fire.avgBuildReturnPct);
  return Number.isFinite(v) && v > 0 ? v : null;
}

function corpusIqSipStepUpPct(s) {
  if (s.sipStepUpEnabled === false) return 0;
  const v = Number(s.sipStepUpPct);
  return Number.isFinite(v) && v >= 0 ? v : Math.max(0, Number(s.inflationPct) || 0);
}

function corpusIqStepUpLabel(pct) {
  return pct > 0 ? `${pct}% yearly SIP step-up` : 'no SIP step-up (flat SIP)';
}

function corpusIqFdTermYears(s) {
  return Number(s.fd && s.fd.termYears) === 5 || (s.fd && s.fd.mode === 'step5') ? 5 : 3;
}

function corpusIqEngineOpts(s) {
  return {
    stepUpPct: corpusIqSipStepUpPct(s), inflationPct: s.inflationPct,
    mfAnnualRate: corpusIqBlendedCagr(s),
    goldAnnualRate: s.goldAnnualRate, reitAnnualRate: s.reitAnnualRate,
    ppf: { ...s.ppf }, fd: { ...s.fd }
  };
}

// Rate assumptions for the multi-source suggestion plan.
function corpusIqPlanRateOpts(s, mfCagr) {
  return {
    mfAnnualRate: mfCagr,
    goldAnnualRate: Number(s.goldAnnualRate) || 0,
    reitAnnualRate: Number(s.reitAnnualRate) || 0,
    ppf: { ...s.ppf },
    fd: { ...s.fd }
  };
}

function corpusIqKpiCard(label, value, sub, colorClass) {
  return `
    <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm">
      <p class="text-xs font-medium text-slate-500 uppercase tracking-wide">${label}</p>
      <p class="mt-2 text-xl font-bold ${colorClass} tabular-nums">${value}</p>
      <p class="mt-1 text-xs text-slate-500">${sub}</p>
    </div>`;
}

function corpusIqSetInput(id, value) {
  const el = $(id);
  if (el && document.activeElement !== el) el.value = value;
}

function renderCorpusIqTab() {
  maybeAutoImportFireTarget();
  const s = loadCorpusIqSettings();
  corpusIqSetInput('cq-gold-return', s.goldAnnualRate);
  corpusIqSetInput('cq-reit-return', s.reitAnnualRate);
  corpusIqSetInput('cq-inflation', s.inflationPct);
  corpusIqSetInput('cq-stepup', s.sipStepUpPct);
  const stepUpEnabled = $('cq-stepup-enabled');
  if (stepUpEnabled) stepUpEnabled.checked = s.sipStepUpEnabled !== false;
  const stepUpInput = $('cq-stepup');
  if (stepUpInput) stepUpInput.disabled = s.sipStepUpEnabled === false;
  corpusIqSetInput('cq-ppf-mode', s.ppf.mode);
  corpusIqSetInput('cq-ppf-start', s.ppf.start);
  corpusIqSetInput('cq-ppf-floor', s.ppf.floor);
  corpusIqSetInput('cq-ppf-bps', s.ppf.bps);
  corpusIqSetInput('cq-fd-mode', s.fd.mode);
  corpusIqSetInput('cq-fd-start', s.fd.start);
  corpusIqSetInput('cq-fd-floor', s.fd.floor);
  corpusIqSetInput('cq-fd-bps', s.fd.bps);
  corpusIqSetInput('cq-fd-tax', s.fd.taxSlab);
  corpusIqSetInput('cq-withdraw-mode', s.withdrawalMode);
  corpusIqSetInput('cq-sizing-mode', s.sizingMode || 'auto');
  corpusIqSetInput('cq-fire-expense', s.fire.monthlyExpense);
  corpusIqSetInput('cq-fire-retire', s.fire.retirementYear);
  corpusIqSetInput('cq-fire-end', s.fire.endYear);
  corpusIqSetInput('cq-fire-other', s.fire.otherMonthlyIncome);
  corpusIqSetInput('cq-fire-postret', s.fire.postRetPct);

  // Render the MF assumptions table with the active suggestion's weights and
  // the user's editable expected CAGRs. Editing a CAGR saves it and recomputes
  // the entire suggestion/projection immediately.
  const solved = corpusIqFireSolve(s);
  const cats = solved.suggestion.mfCategories;
  const body = $('cq-mf-body');
  if (body) {
    body.innerHTML = cats.map(cat => `
      <tr class="hover:bg-slate-50/60">
        <td class="px-2 py-1.5 font-medium text-slate-800">${escapeHtml(cat.name)}</td>
        <td class="px-2 py-1.5 text-slate-500">${escapeHtml(cat.category)}</td>
        <td class="px-2 py-1.5 text-right text-slate-600 tabular-nums whitespace-nowrap"><span data-cq-weight="${escapeHtml(cat.id)}">${cat.weight}%</span></td>
        <td class="px-2 py-1.5"><input type="number" min="0" max="35" step="0.1" data-cq-mf-id="${escapeHtml(cat.id)}" value="${cat.cagr}" aria-label="${escapeHtml(cat.name)} expected CAGR %" class="w-16 rounded border border-slate-300 px-1.5 py-1 text-right text-xs tabular-nums" /></td>
      </tr>`).join('');
    body.querySelectorAll('input[data-cq-mf-id]').forEach(inp => {
      inp.addEventListener('input', () => {
        const id = inp.dataset.cqMfId;
        const st = loadCorpusIqSettings();
        const cat = st.mfCategories.find(c => c.id === id);
        if (cat) cat.cagr = Math.max(0, Number(inp.value) || 0);
        saveCorpusIqSettings({ mfCategories: st.mfCategories });
        renderCorpusIqResults();
      });
    });
  }

  renderCorpusIqResults(solved);
}

function renderCorpusIqResults(preSolved = null) {
  const s = loadCorpusIqSettings();
  const solved = preSolved || corpusIqFireSolve(s);
  const sug = solved.suggestion;
  const proj = sug.projection;

  const totalEl = $('cq-total-sip');
  if (totalEl) totalEl.textContent = formatINR(sug.monthlySip);
  const cagrEl = $('cq-mf-cagr');
  if (cagrEl) cagrEl.textContent = `${sug.mfCagr.toFixed(2)}%`;
  const ppfBps = $('cq-ppf-bps-val'); if (ppfBps) ppfBps.textContent = String(s.ppf.bps);
  const fdBps = $('cq-fd-bps-val'); if (fdBps) fdBps.textContent = String(s.fd.bps);
  const fdHint = $('cq-fd-hint');
  if (fdHint) {
    const term = corpusIqFdTermYears(s);
    const drop = ((Number(s.fd.bps) || 0) * term).toFixed(0);
    fdHint.textContent = `${term}-year lump-sum term deposit (not a monthly SIP): each year's FD budget is booked once at the start of the year. Rate starts at ${Number(s.fd.start) || 0}%, stays fixed for each ${term}-year term, and renews ${drop} bps lower per renewal (floor ${Number(s.fd.floor) || 0}%).`;
  }
  const stepEnabledEl = $('cq-stepup-enabled');
  if (stepEnabledEl) stepEnabledEl.checked = s.sipStepUpEnabled !== false;
  const stepInputEl = $('cq-stepup');
  if (stepInputEl) stepInputEl.disabled = s.sipStepUpEnabled === false;

  // Keep the weight column in the MF assumptions table in sync with the tier
  // suggestion without rebuilding the CAGR inputs while the user types.
  const weightTotal = sug.mfCategories.reduce((sum, c) => sum + Math.max(0, Number(c.weight) || 0), 0);
  const weightMap = new Map(sug.mfCategories.map(c => [c.id, c.weight]));
  document.querySelectorAll('#cq-mf-body [data-cq-weight]').forEach(el => {
    const w = Math.max(0, Number(weightMap.get(el.dataset.cqWeight)) || 0);
    const pct = weightTotal > 0 ? (w / weightTotal) * 100 : 0;
    el.textContent = `${Number.isInteger(pct) ? pct : pct.toFixed(1)}%`;
  });

  const cards = $('corpusiq-kpi-cards');
  if (cards) {
    if (proj && sug.monthlySip > 0) {
      const modeLabel = s.withdrawalMode === 'waterfall' ? 'waterfall SWP' : 'pro-rata SWP';
      const sizingLabel = sug.usesFirePlanSizing ? 'FIRE-target sizing' : 'sleeve-path exact sizing';
      const stepUpPct = sug.sipStepUpPct != null ? sug.sipStepUpPct : corpusIqSipStepUpPct(s);
      const stepUpShort = stepUpPct > 0 ? `${stepUpPct}% step-up` : 'flat SIP (no step-up)';
      cards.innerHTML =
        corpusIqKpiCard('Corpus at Horizon', formatINRCr(proj.finalBalance), `Projected end of ${proj.lastYear} • retirement corpus ${formatINRCr(proj.retirementCorpus)}`, 'text-indigo-600') +
        corpusIqKpiCard('Suggestion SIP (Year 1)', formatINR(sug.monthlySip), `${sug.tier[0].toUpperCase() + sug.tier.slice(1)} tier • ${stepUpShort} • ${sizingLabel}`, 'text-emerald-600') +
        corpusIqKpiCard('Invested Till Retirement', formatINRCr(proj.cumInvested), `${proj.yearsToRetire} yrs contributions • ₹0/mo after ${proj.retirementYear - 1}`, 'text-slate-900') +
        corpusIqKpiCard('Blended XIRR', `${(proj.xirr || 0).toFixed(2)}%`, `MF CAGR ${sug.mfCagr.toFixed(2)}% • ${modeLabel}`, 'text-violet-600');
    } else {
      cards.innerHTML =
        corpusIqKpiCard('Corpus at Horizon', formatINRCr(0), 'Enter a retirement year after the current year', 'text-indigo-600') +
        corpusIqKpiCard('Suggestion SIP (Year 1)', formatINR(0), 'No suggestion yet', 'text-emerald-600') +
        corpusIqKpiCard('Invested Till Retirement', formatINRCr(0), 'No contributions projected', 'text-slate-900') +
        corpusIqKpiCard('Blended XIRR', '0.00%', `MF CAGR ${sug.mfCagr.toFixed(2)}%`, 'text-violet-600');
    }
  }

  renderCorpusIqFire(s, solved);
}

// Expected blended annual return (percent) of a sleeve allocation under the
// current rate assumptions. `mfCagr` is the blended MF CAGR for the tier's
// MF composition preset.
function corpusIqSleeveRatePct(key, s, mfCagr) {
  if (key === 'mf') return mfCagr;
  if (key === 'fd') return (Number(s.fd.start) || 0) * (1 - (Number(s.fd.taxSlab) || 0) / 100);
  if (key === 'ppf') return Number(s.ppf.start) || 0;
  if (key === 'gold') return Number(s.goldAnnualRate) || 0;
  if (key === 'reit') return Number(s.reitAnnualRate) || 0;
  return 0;
}

function corpusIqExpectedReturnPct(allocation, s, mfCagr) {
  return CQ_SIP_KEYS.reduce((sum, k) =>
    sum + (Number(allocation[k]) || 0) / 100 * corpusIqSleeveRatePct(k, s, mfCagr), 0);
}

// Pick a risk tier. With a FIRE build return, use the lowest-risk tier that
// meets it; otherwise fall back to the horizon-based baseline.
function corpusIqPickTier(s, yearsToRetire) {
  const order = ['conservative', 'balanced', 'aggressive'];
  const tierInfo = (t) => {
    // Use the user's editable expected CAGRs with the tier's preset weights.
    const mfCategories = corpusIqMfPresetCategories(t, s.mfCategories);
    const mfCagr = corpusIqMfCagr(mfCategories);
    return {
      tier: t, allocation: CORPUSIQ_ALLOCATION_PRESETS[t], mfCategories, mfCagr,
      expectedReturnPct: corpusIqExpectedReturnPct(CORPUSIQ_ALLOCATION_PRESETS[t], s, mfCagr)
    };
  };
  const targetAvg = corpusIqTargetAvg(s);
  if (targetAvg == null) return tierInfo(corpusIqRiskTierForHorizon(yearsToRetire));
  // With a FIRE build return supplied, pick the lowest-risk tier that meets it.
  let info = tierInfo(order[0]);
  for (let i = 1; i < order.length && info.expectedReturnPct + 1e-9 < targetAvg; i++) {
    info = tierInfo(order[i]);
  }
  return info;
}

// Solve the FIRE SIP. When a FIRE plan build return exists, size the total SIP
// to the same FIRE target corpus using the chosen yearly SIP step-up (optional,
// 0 when disabled), then split it across the tier.
function corpusIqFireSolve(s) {
  const f = s.fire;
  const currentYear = new Date().getFullYear();
  const yearsToRetireInput = Math.max(0, Math.round(Number(f.retirementYear) || currentYear) - currentYear);
  const tier = corpusIqPickTier(s, yearsToRetireInput);
  const targetAvg = corpusIqTargetAvg(s);
  const hasFireBuild = targetAvg != null;
  const requestedSizing = (s.sizingMode === 'fire' || s.sizingMode === 'exact') ? s.sizingMode : 'auto';
  let sizing = requestedSizing;
  if (sizing === 'auto') sizing = hasFireBuild ? 'fire' : 'exact';
  if (sizing === 'fire' && !hasFireBuild) sizing = 'exact';
  const usesFirePlanSizing = sizing === 'fire';
  const buildReturnPct = hasFireBuild ? targetAvg : tier.expectedReturnPct;
  const sipStepUpPct = corpusIqSipStepUpPct(s);
  const stepUpMatchesFire = Math.abs(sipStepUpPct - (Number(s.inflationPct) || 0)) < 1e-9;
  const plan = computeFirePlan({
    monthlyExpense: f.monthlyExpense, inflationPct: s.inflationPct,
    retirementYear: f.retirementYear, endYear: f.endYear,
    otherMonthlyIncome: f.otherMonthlyIncome, preRetPct: buildReturnPct, postRetPct: f.postRetPct, currentYear
  });
  const yearsToRetire = Math.max(0, plan.retirementYear - currentYear);
  let monthlySip = 0, sim = null, projection = null, exactMonthlySip = null;
  if (plan.corpusNeeded > 0 && yearsToRetire >= 1) {
    const basePlanOpts = {
      currentYear,
      retirementYear: plan.retirementYear,
      endYear: plan.endYear,
      monthlyExpense: Number(f.monthlyExpense) || 0,
      otherMonthlyIncome: Number(f.otherMonthlyIncome) || 0,
      inflationPct: Number(s.inflationPct) || 0,
      stepUpPct: sipStepUpPct,
      allocation: tier.allocation,
      ...corpusIqPlanRateOpts(s, tier.mfCagr),
      withdrawalMode: s.withdrawalMode
    };
    // Always compute the sleeve-path exact SIP as a comparison / alternative
    // to the FIRE-target SIP, so the user can see how much of the FIRE SIP is
    // conservative under their editable return assumptions.
    const exact = solveCorpusIqPlanSip(basePlanOpts);
    exactMonthlySip = exact.monthlySip || 0;
    const fireTargetSip = stepUpMatchesFire
      ? (plan.sipNeeded || 0)
      : requiredMonthlySip({
        target: plan.corpusNeeded, years: yearsToRetire,
        annualReturn: buildReturnPct / 100, growth: sipStepUpPct / 100
      });
    monthlySip = usesFirePlanSizing ? fireTargetSip : exactMonthlySip;
    const sipSplit = Object.fromEntries(
      CQ_SIP_KEYS.map(k => [k, monthlySip * (Number(tier.allocation[k]) || 0) / 100])
    );
    sim = simulateCorpusIq({
      ...corpusIqEngineOpts(s),
      mfAnnualRate: tier.mfCagr,
      stepUpPct: sipStepUpPct,
      horizonYears: yearsToRetire,
      sip: sipSplit
    });
    // Full multi-source plan: contributions every month until retirement
    // (growing yearly by the chosen optional step-up), then zero contributions
    // and a merged SWP from all sleeves using each sleeve's own rate path.
    projection = simulateCorpusIqPlan({ ...basePlanOpts, monthlySip });
  }
  return {
    plan, yearsToRetire,
    suggestion: {
      ...tier, monthlySip, exactMonthlySip, sim, projection,
      sizing, buildReturnPct, usesFirePlanSizing,
      sipStepUpPct, stepUpMatchesFire
    }
  };
}

let cqLastSuggestion = null;

function renderCorpusIqFire(s, solved = null) {
  const f = s.fire;
  const result = solved || corpusIqFireSolve(s);
  const { plan, yearsToRetire, suggestion } = result;
  const projection = suggestion.projection;
  cqLastSuggestion = suggestion;
  const cqSip = suggestion.monthlySip;
  const currentCorpus = computeOverview(state).portfolioValue;
  const gap = plan.corpusNeeded - currentCorpus;
  const targetAvg = corpusIqTargetAvg(s);
  const inflationPct = Number(s.inflationPct) || 0;
  const swpRetPct = Number(f.postRetPct) || 0;
  const sipStepUpPct = suggestion.sipStepUpPct != null ? suggestion.sipStepUpPct : corpusIqSipStepUpPct(s);
  const stepUpLabel = corpusIqStepUpLabel(sipStepUpPct);
  const fdTermYears = corpusIqFdTermYears(s);

  const inputsNow = {
    monthlyExpense: f.monthlyExpense, inflationPct: s.inflationPct,
    retirementYear: f.retirementYear, endYear: f.endYear,
    otherMonthlyIncome: f.otherMonthlyIncome, postRetPct: f.postRetPct
  };
  const fireInputKeys = ['monthlyExpense', 'inflationPct', 'retirementYear', 'endYear', 'otherMonthlyIncome', 'postRetPct'];

  // Saved FIRE target banner (written by the FIRE tab or this tab's save).
  const banner = $('cq-fire-saved-banner');
  let saved = loadFirePlan();
  if (saved && saved.corpusNeeded > 0 && saved.sipSource === 'corpusiq' &&
      saved.calcVersion !== FIRE_CALC_VERSION && yearsToRetire >= 1 && suggestion.monthlySip > 0 &&
      fireInputKeys.every(k => Math.abs((Number(inputsNow[k]) || 0) - (Number(saved[k]) || 0)) < 0.0001)) {
    // Older CorpusIQ saves used the annual FIRE formula and MF-only return;
    // refresh the saved target in place once the plan is recomputed correctly.
    saved = {
      ...saved, ...plan,
      preRetPct: suggestion.buildReturnPct,
      sipNeeded: suggestion.monthlySip,
      sipSource: 'corpusiq',
      calcVersion: FIRE_CALC_VERSION
    };
    try { localStorage.setItem(STORAGE_KEYS.firePlan, JSON.stringify(saved)); } catch { /* storage blocked */ }
  }
  if (banner) {
    if (saved && saved.corpusNeeded > 0) {
      banner.classList.remove('hidden');
      const t = $('cq-fire-saved-text');
      if (t) t.innerHTML = `Saved FIRE target: corpus <strong>${formatINRCr(saved.corpusNeeded)}</strong> at ${saved.retirementYear} • inflation ${saved.inflationPct}% • avg return ${saved.preRetPct}%/yr • SWP return ${saved.postRetPct}%/yr • SIP <strong>${formatINR(saved.sipNeeded || 0)}/mo</strong>${saved.sipSource === 'corpusiq' ? ' (via CorpusIQ)' : ''}`;
    } else {
      banner.classList.add('hidden');
    }
  }

  const cards = $('cq-fire-kpi-cards');
  if (cards) {
    cards.innerHTML =
      corpusIqKpiCard('FIRE Corpus Needed', formatINRCr(plan.corpusNeeded), `Funds SWP till ${plan.endYear} • ${plan.retirementYears} yrs`, 'text-violet-600') +
      corpusIqKpiCard('Expense at Retirement', formatINR(plan.netMonthlyAtRetire), `${formatINR(f.monthlyExpense)}/mo today • ${inflationPct}% CPI`, 'text-slate-900') +
      corpusIqKpiCard('CorpusIQ SIP Needed', formatINR(cqSip), yearsToRetire >= 1 ? (suggestion.usesFirePlanSizing ? `Year-1 total • FIRE ${suggestion.buildReturnPct}%/yr • ${stepUpLabel}` : `Year-1 total • ~${suggestion.expectedReturnPct.toFixed(1)}%/yr expected • ${stepUpLabel}`) : 'Retire year must be after the current year', 'text-indigo-600') +
      corpusIqKpiCard('Corpus Gap', formatINRCr(Math.max(0, gap)), `Current corpus ${formatINRCr(currentCorpus)}`, gap <= 0 ? 'text-emerald-600' : 'text-amber-600');
  }

  // Read-back of the FIRE inputs used for the suggestion.
  const basis = $('cq-fire-basis');
  if (basis) {
    const basisCard = (label, value, sub) => `
      <div class="rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2">
        <p class="text-[10px] font-semibold uppercase tracking-wide text-slate-500">${label}</p>
        <p class="mt-1 text-sm font-bold text-slate-900 tabular-nums">${value}</p>
        <p class="mt-0.5 text-[11px] text-slate-500">${sub}</p>
      </div>`;
    const avgValue = targetAvg != null ? `${targetAvg}%/yr` : `~${suggestion.expectedReturnPct.toFixed(2)}%/yr`;
    const avgSub = targetAvg != null
      ? `FIRE build return • suggested allocation ~${suggestion.expectedReturnPct.toFixed(2)}%/yr`
      : 'Suggested multi-asset blend';
    basis.innerHTML =
      basisCard('FIRE Corpus Needed', formatINRCr(plan.corpusNeeded), `Retire ${plan.retirementYear} • ${plan.retirementYears} yrs SWP`) +
      basisCard('Inflation', `${inflationPct}%/yr`, 'Expenses inflate through SWP') +
      basisCard('Total Avg Return (Building)', avgValue, avgSub) +
      basisCard('Return During SWP', `${swpRetPct}%/yr`, 'Post-retirement corpus return');
  }

  // Suggested plan card: tier, per-sleeve SIP split, MF composition.
  const sugBox = $('cq-fire-suggestion');
  const sugSub = $('cq-fire-suggestion-sub');
  if (sugBox) {
    if (sugSub) {
      sugSub.textContent = yearsToRetire >= 1
        ? (suggestion.usesFirePlanSizing
          ? (suggestion.stepUpMatchesFire
            ? `${suggestion.tier[0].toUpperCase() + suggestion.tier.slice(1)} tier • ${yearsToRetire} yrs to retirement • total SIP matches FIRE tab (${suggestion.buildReturnPct}%/yr build return + ${inflationPct}%/yr inflation step-up)`
            : `${suggestion.tier[0].toUpperCase() + suggestion.tier.slice(1)} tier • ${yearsToRetire} yrs to retirement • sized to the FIRE target corpus at ${suggestion.buildReturnPct}%/yr build return with ${stepUpLabel}`)
          : `${suggestion.tier[0].toUpperCase() + suggestion.tier.slice(1)} tier • ${yearsToRetire} yrs to retirement • ${stepUpLabel} • sized on editable sleeve paths so the merged SWP ends at ₹0`)
        : 'Enter a retirement year after the current year to see a suggestion.';
    }
    const sleeveChips = CQ_SIP_KEYS.map(k => {
      const amt = cqSip * (Number(suggestion.allocation[k]) || 0) / 100;
      const isFd = k === 'fd';
      const amountLabel = isFd ? `${formatINR(amt * 12)}/yr` : `${formatINR(amt)}/mo`;
      const detailLabel = isFd
        ? `${suggestion.allocation[k]}% • ${formatINR(amt)}/mo set aside`
        : `(${suggestion.allocation[k]}%)`;
      return `<span class="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-white border border-slate-200 text-xs" data-sleeve="${k}" data-monthly="${amt}">
        <span class="w-2 h-2 rounded-full" style="background:${CQ_ASSET_META[k].color}"></span>
        <span class="font-medium text-slate-700">${CQ_ASSET_META[k].label}${isFd ? ` (${fdTermYears}-yr term)` : ''}</span>
        <span class="font-semibold text-slate-900 tabular-nums">${amountLabel}</span>
        <span class="text-slate-400 tabular-nums">${detailLabel}</span>
      </span>`;
    }).join('');
    const mfTotalWeight = suggestion.mfCategories.reduce((sum, c) => sum + Math.max(0, Number(c.weight) || 0), 0);
    const mfCategoryShare = (category) => mfTotalWeight > 0
      ? suggestion.mfCategories.filter(c => c.category === category)
        .reduce((sum, c) => sum + Math.max(0, Number(c.weight) || 0), 0) / mfTotalWeight * 100
      : 0;
    const eqWeight = Math.round(mfCategoryShare('Equity'));
    const hyWeight = Math.round(mfCategoryShare('Hybrid'));
    const dtWeight = Math.round(mfCategoryShare('Debt'));
    const mfSip = cqSip * (Number(suggestion.allocation.mf) || 0) / 100;
    const mfRows = suggestion.mfCategories
      .filter(c => (Number(c.weight) || 0) > 0)
      .map(c => {
        const weight = Number(c.weight) || 0;
        const share = mfTotalWeight > 0 ? weight / mfTotalWeight : 0;
        const weightPct = share * 100;
        const weightText = Number.isInteger(weightPct) ? String(weightPct) : weightPct.toFixed(1);
        return `<tr class="border-t border-slate-100">
          <td class="px-3 py-1.5 text-slate-700">${escapeHtml(c.name)}</td>
          <td class="px-2 py-1.5 text-slate-500 whitespace-nowrap">${escapeHtml(c.category)}</td>
          <td class="px-2 py-1.5 text-right text-slate-700 tabular-nums whitespace-nowrap">${weightText}%</td>
          <td class="px-2 py-1.5 text-right text-slate-600 tabular-nums whitespace-nowrap">${(Number(c.cagr) || 0).toFixed(1)}%</td>
          <td class="px-3 py-1.5 text-right font-semibold text-slate-900 tabular-nums whitespace-nowrap">${formatINR(mfSip * share)}/mo</td>
        </tr>`;
      }).join('');
    const firstAcc = projection && projection.accumulationRows && projection.accumulationRows[0];
    const fdDropBps = (Number(s.fd.bps) || 0) * fdTermYears;
    const fdModeLabel = `${fdTermYears}-yr term deposit • ${fdDropBps.toFixed(0)} bps drop per renewal`;
    const fdMonthlySetAside = cqSip * (Number(suggestion.allocation.fd) || 0) / 100;
    const ppfModeLabel = s.ppf.mode === 'step5'
      ? 'step-down every 5 yrs'
      : (s.ppf.mode === 'constant' ? 'constant rate' : `glide ${Number(s.ppf.bps) || 0} bps/yr`);
    const sleeveRateText = (k) => {
      if (k === 'mf') return `${suggestion.mfCagr.toFixed(2)}% blended CAGR`;
      if (k === 'fd') return `${(firstAcc ? firstAcc.fdNetRatePct : (Number(s.fd.start) || 0) * (1 - (Number(s.fd.taxSlab) || 0) / 100)).toFixed(2)}% net Yr 1 • ${fdModeLabel}`;
      if (k === 'ppf') return `${(firstAcc ? firstAcc.ppfRatePct : (Number(s.ppf.start) || 0)).toFixed(2)}% Yr 1 • ${ppfModeLabel}`;
      if (k === 'gold') return `${(Number(s.goldAnnualRate) || 0).toFixed(2)}% CAGR`;
      return `${(Number(s.reitAnnualRate) || 0).toFixed(2)}% CAGR`;
    };
    const sleeveRows = CQ_SIP_KEYS.map(k => {
      const amt = cqSip * (Number(suggestion.allocation[k]) || 0) / 100;
      const isFd = k === 'fd';
      const investmentCell = isFd
        ? `<td class="px-2 py-1.5 text-right font-semibold text-slate-900 tabular-nums whitespace-nowrap">${formatINR(amt * 12)}/yr <span class="block text-[9px] font-normal text-slate-400">${formatINR(amt)}/mo set aside • ${fdTermYears}-yr FD</span></td>`
        : `<td class="px-2 py-1.5 text-right font-semibold text-slate-900 tabular-nums whitespace-nowrap">${formatINR(amt)}/mo</td>`;
      return `<tr class="border-t border-slate-100">
        <td class="px-3 py-1.5 font-medium text-slate-800 whitespace-nowrap"><span class="inline-block w-2 h-2 rounded-full mr-1.5" style="background:${CQ_ASSET_META[k].color}"></span>${CQ_ASSET_META[k].label}</td>
        <td class="px-2 py-1.5 text-right text-slate-500 tabular-nums whitespace-nowrap">${suggestion.allocation[k]}%</td>
        ${investmentCell}
        <td class="px-3 py-1.5 text-right text-slate-500 whitespace-nowrap">${sleeveRateText(k)}</td>
      </tr>`;
    }).join('');
    let outcomeText = '';
    if (projection) {
      if (projection.totalShortfall > 1) {
        outcomeText = `Projected shortfall under these sleeve paths: <strong class="text-rose-700">${formatINRCr(projection.totalShortfall)}</strong> — increase the SIP/returns or revisit the tier.`;
      } else if (projection.finalBalance > 1) {
        outcomeText = `Projected surplus at end of ${projection.lastYear}: <strong class="text-emerald-700">${formatINRCr(projection.finalBalance)}</strong> because the multi-source sleeve paths outgrow the FIRE tab's flat SWP return.`;
      } else {
        outcomeText = `Merged multi-source SWP funds the plan through ${projection.lastYear} and ends at ₹0.`;
      }
      if (suggestion.usesFirePlanSizing && suggestion.exactMonthlySip != null
        && Math.abs(suggestion.exactMonthlySip - cqSip) > 1) {
        outcomeText += ` Sleeve-path exact SIP for ₹0 by ${projection.lastYear}: <strong>${formatINR(suggestion.exactMonthlySip)}/mo</strong> — switch “SIP sizing basis” to “Sleeve-path exact” to use it.`;
      }
      if (projection.retirementCorpus > 0) {
        outcomeText += ` Contributions stop after ${projection.retirementYear - 1}; ${projection.retirementYear} onward is redemption only.`;
      }
    }
    sugBox.innerHTML = `
      <div class="flex flex-wrap gap-2">${sleeveChips}</div>
      <div class="mt-3 grid grid-cols-1 sm:grid-cols-3 gap-2 text-xs">
        <div class="rounded-lg bg-white border border-slate-200 px-3 py-2"><span class="text-slate-500">MF sleeve blend:</span> <strong class="text-indigo-700 tabular-nums">${suggestion.mfCagr.toFixed(2)}% CAGR</strong></div>
        <div class="rounded-lg bg-white border border-slate-200 px-3 py-2"><span class="text-slate-500">MF composition:</span> <strong class="text-slate-800 tabular-nums">${eqWeight}% equity · ${hyWeight}% hybrid · ${dtWeight}% debt</strong></div>
        <div class="rounded-lg bg-white border border-slate-200 px-3 py-2"><span class="text-slate-500">Portfolio expected return:</span> <strong class="${targetAvg == null || suggestion.expectedReturnPct >= targetAvg ? 'text-emerald-700' : 'text-amber-700'} tabular-nums">~${suggestion.expectedReturnPct.toFixed(2)}%/yr</strong>${targetAvg != null ? ` <span class="text-slate-400">(target ${targetAvg}%)</span>` : ''}</div>
      </div>
      <div class="mt-3 rounded-lg bg-white border border-slate-200 overflow-hidden">
        <div class="flex flex-wrap items-center justify-between gap-2 px-3 py-2 border-b border-slate-200">
          <p class="text-xs font-semibold text-slate-800">How Much to Invest in Each Sleeve — Year 1</p>
          <p class="text-[11px] text-slate-500">Monthly budget <strong class="text-slate-800 tabular-nums">${formatINR(cqSip)}/mo</strong> • FD booked as a ${fdTermYears}-yr term deposit • ${sipStepUpPct > 0 ? `step-up <strong class="text-slate-800 tabular-nums">${sipStepUpPct}%/yr</strong>` : '<strong class="text-slate-800">flat SIP</strong> (step-up off)'}</p>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-left text-[11px]">
            <thead class="bg-slate-50 text-[10px] uppercase tracking-wide text-slate-500">
              <tr><th class="px-3 py-1.5">Sleeve</th><th class="px-2 py-1.5 text-right">Allocation</th><th class="px-2 py-1.5 text-right">Monthly SIP / FD Term</th><th class="px-3 py-1.5 text-right">Return Assumption</th></tr>
            </thead>
            <tbody class="divide-y divide-slate-50">${sleeveRows}</tbody>
          </table>
        </div>
        <p class="px-3 py-2 text-[10px] text-slate-400 border-t border-slate-100">Fixed Deposits are not a monthly SIP: the ${formatINR(fdMonthlySetAside)}/mo FD set-aside is pooled and booked once a year as a ${fdTermYears}-year lump-sum term deposit. Each deposit locks its rate for the term and renews at the stepped-down rate on maturity.</p>
      </div>
      ${mfRows ? `<div class="mt-3 rounded-lg bg-white border border-slate-200 overflow-hidden">
        <div class="flex flex-wrap items-center justify-between gap-2 px-3 py-2 border-b border-slate-200">
          <p class="text-xs font-semibold text-slate-800">Suggested Mutual Fund Composition</p>
          <p class="text-[11px] text-slate-500">MF sleeve <strong class="text-slate-800 tabular-nums">${formatINR(mfSip)}/mo</strong> · blended <strong class="text-indigo-700 tabular-nums">${suggestion.mfCagr.toFixed(2)}% CAGR</strong></p>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-left text-[11px]">
            <thead class="bg-slate-50 text-[10px] uppercase tracking-wide text-slate-500">
              <tr>
                <th class="px-3 py-1.5">Fund Style</th>
                <th class="px-2 py-1.5">Type</th>
                <th class="px-2 py-1.5 text-right">Weight</th>
                <th class="px-2 py-1.5 text-right">Exp. CAGR</th>
                <th class="px-3 py-1.5 text-right">Monthly SIP</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-50">${mfRows}</tbody>
          </table>
        </div>
      </div>` : ''}
      ${outcomeText ? `<p class="mt-2 text-[11px] text-slate-600">${outcomeText}</p>` : ''}
      <p class="mt-2 text-[11px] text-slate-400">${suggestion.usesFirePlanSizing ? (suggestion.stepUpMatchesFire ? `Total SIP matches the FIRE tab (${suggestion.buildReturnPct}%/yr build return, ${inflationPct}%/yr inflation step-up) and is split across the sleeves above. ` : `Total SIP is sized to the same FIRE target corpus at ${suggestion.buildReturnPct}%/yr build return with ${stepUpLabel} and split across the sleeves above. `) + `Switch “SIP sizing basis” to “Sleeve-path exact” to size from the editable sleeve returns. ` : `Total SIP is solved on the editable sleeve return paths with ${stepUpLabel}, so the merged multi-source SWP lands at ₹0 at the end year. `}MF preset “${suggestion.tier}” — edit expected CAGRs and return paths in Assumptions; the plan recalculates automatically. Expected returns are illustrative assumptions, not guarantees.</p>`;
  }

  const swpNote = $('cq-swp-note');
  if (swpNote) {
    swpNote.innerHTML = plan.corpusNeeded > 0
      ? `Starting corpus at ${plan.retirementYear}: <strong>${formatINRCr(plan.corpusNeeded)}</strong>. Corpus Left is the end-of-year balance after monthly withdrawals. When the SWP return (${swpRetPct}%/yr) is above inflation (${inflationPct}%/yr), it can rise in early years, then depletes to ₹0 by ${plan.endYear}.`
      : '';
  }

  const body = $('cq-swp-body');
  if (body) {
    body.innerHTML = plan.swpSchedule.length ? plan.swpSchedule.map(row => `
      <tr class="hover:bg-slate-50 transition">
        <td class="px-4 py-2.5 text-xs font-medium text-slate-700 whitespace-nowrap">${row.year}</td>
        <td class="px-4 py-2.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap">${formatINR(row.corpusStart)}</td>
        <td class="px-4 py-2.5 text-right text-xs font-semibold text-emerald-700 tabular-nums whitespace-nowrap">${formatINR(row.monthly)}</td>
        <td class="px-4 py-2.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap">${formatINR(row.annual)}</td>
        <td class="px-4 py-2.5 text-right text-xs font-semibold ${row.corpusLeft < 0 ? 'text-rose-600' : 'text-slate-700'} tabular-nums whitespace-nowrap">${formatINR(row.corpusLeft)}</td>
      </tr>`).join('')
      : '<tr><td colspan="5" class="px-4 py-8 text-center text-xs text-slate-400">Enter a retirement year after the current year to see the SWP schedule.</td></tr>';
  }

  renderCorpusIqMultiSourcePlan(s, suggestion);

  const note = $('cq-fire-note');
  if (note) {
    const matchesSaved = saved && fireInputKeys
      .every(k => Math.abs((Number(inputsNow[k]) || 0) - (Number(saved[k]) || 0)) < 0.0001) &&
      Math.abs((Number(saved.corpusNeeded) || 0) - plan.corpusNeeded) < 1;
    note.innerHTML = saved && saved.corpusNeeded > 0
      ? (matchesSaved
        ? `Saved FIRE target: <strong>${formatINRCr(saved.corpusNeeded)}</strong> at ${saved.retirementYear} (SIP ${formatINR(saved.sipNeeded || 0)}/mo${saved.sipSource === 'corpusiq' ? ' via CorpusIQ' : ''}). Shows on Overview.`
        : `Saved target <strong>${formatINRCr(saved.corpusNeeded)}</strong> at ${saved.retirementYear} differs from the current calculation (${formatINRCr(plan.corpusNeeded)}) — click “Set as FIRE Target” to update.`)
      : 'No FIRE target saved yet — click “Set as FIRE Target” to pin this number to the Overview tab.';
  }
}

// Year-by-year multi-source projection (contributions stop at retirement) and
// the merged source-by-source SWP redemption ledger.
function renderCorpusIqMultiSourcePlan(s, suggestion) {
  const proj = suggestion.projection;
  const planSub = $('cq-plan-sub');
  const planBody = $('cq-plan-body');
  const planNote = $('cq-plan-note');
  const multiNote = $('cq-multi-swp-note');
  const multiBody = $('cq-multi-swp-body');
  const rateBody = $('cq-rate-path-body');
  const rateNote = $('cq-rate-path-note');
  const modeLabel = s.withdrawalMode === 'waterfall'
    ? 'Waterfall — redeem FD → PPF → Gold → REITs → Mutual Funds'
    : 'Pro-rata across all sources';

  if (planSub) {
    const stepUpPct = suggestion.sipStepUpPct != null ? suggestion.sipStepUpPct : corpusIqSipStepUpPct(s);
    const stepUpText = stepUpPct > 0 ? `${stepUpPct}%/yr yearly SIP step-up` : 'flat SIP (no step-up)';
    planSub.textContent = proj
      ? `Suggested ${formatINR(suggestion.monthlySip)}/mo total SIP (Year 1) • ${stepUpText} • ${proj.yearsToRetire} contribution years (${proj.retirementYear - 1} is the last SIP year) • ${proj.retirementYears} redemption years (${proj.retirementYear}–${proj.lastYear}) • ${modeLabel}`
      : 'Enter a valid retirement year and live-till year to build the progression.';
  }

  if (planBody) {
    planBody.innerHTML = proj && proj.rows.length ? proj.rows.map(row => {
      const isRedeem = row.phase === 'Redeem';
      const firstRedeem = isRedeem && row.planYearIndex === proj.yearsToRetire + 1;
      const rowClass = firstRedeem ? 'bg-indigo-50/70' : 'hover:bg-slate-50/60';
      const phaseBadge = isRedeem
        ? '<span class="inline-flex px-1.5 py-0.5 rounded-full text-[10px] font-semibold bg-emerald-50 text-emerald-700">Redeem</span>'
        : '<span class="inline-flex px-1.5 py-0.5 rounded-full text-[10px] font-semibold bg-indigo-50 text-indigo-700">Invest</span>';
      const fdDeposit = Number(row.fdDepositThisYear) || 0;
      const fdBookedNote = fdDeposit > 0
        ? `<span class="block text-[9px] font-normal text-sky-600">+${formatINR(fdDeposit)} ${row.fdTenureYears || corpusIqFdTermYears(s)}-yr FD</span>`
        : '';
      return `<tr class="${rowClass}">
        <td class="px-3 py-1.5 text-xs font-medium text-slate-700 whitespace-nowrap">${row.year}</td>
        <td class="px-2 py-1.5 whitespace-nowrap">${phaseBadge}</td>
        <td class="px-2 py-1.5 text-right text-xs tabular-nums whitespace-nowrap ${row.sipMonthly > 0 ? 'text-indigo-700 font-medium' : 'text-slate-300'}">${row.sipMonthly > 0 ? formatINR(row.sipMonthly) : '—'}</td>
        <td class="px-2 py-1.5 text-right text-xs tabular-nums whitespace-nowrap ${row.swpMonthly > 0 ? 'text-emerald-700 font-medium' : 'text-slate-300'}">${row.swpMonthly > 0 ? formatINR(row.swpMonthly) : '—'}</td>
        <td class="px-2 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap" title="${formatINR(row.balances.mf)}">${formatINRCr(row.balances.mf)}</td>
        <td class="px-2 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap" title="${formatINR(row.balances.fd)}${fdDeposit > 0 ? ` • ${formatINR(fdDeposit)} booked as a ${row.fdTenureYears || corpusIqFdTermYears(s)}-year term deposit` : ''}">${formatINRCr(row.balances.fd)}${fdBookedNote}</td>
        <td class="px-2 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap" title="${formatINR(row.balances.ppf)}">${formatINRCr(row.balances.ppf)}</td>
        <td class="px-2 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap" title="${formatINR(row.balances.gold)}">${formatINRCr(row.balances.gold)}</td>
        <td class="px-2 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap" title="${formatINR(row.balances.reit)}">${formatINRCr(row.balances.reit)}</td>
        <td class="px-3 py-1.5 text-right text-xs font-semibold text-slate-900 tabular-nums whitespace-nowrap" title="${formatINR(row.totalCorpus)}">${formatINRCr(row.totalCorpus)}</td>
      </tr>`;
    }).join('') : '<tr><td colspan="10" class="px-4 py-8 text-center text-xs text-slate-400">Enter a retirement year after the current year to see the year-by-year plan.</td></tr>';
  }

  if (planNote) {
    if (!proj) {
      planNote.textContent = '';
    } else {
      const fdTerm = corpusIqFdTermYears(s);
      const fdDrop = ((Number(s.fd.bps) || 0) * fdTerm).toFixed(0);
      const firstAcc = proj.accumulationRows[0];
      const firstFd = firstAcc ? firstAcc.fdDepositThisYear : 0;
      const fdText = `FD is not a monthly SIP: each plan year's FD allocation is pooled and booked at the start of the year as one lump-sum ${fdTerm}-year term deposit (Year 1: ${formatINR(firstFd)}/yr); each deposit locks its post-tax rate for ${fdTerm} years and renews ${fdDrop} bps lower per renewal (floor ${Number(s.fd.floor) || 0}%). Retirement withdrawals assume FDs can be redeemed without premature-withdrawal penalty.`;
      const ppfText = `PPF compounds the monthly contribution at its yearly path rate (${Number(s.ppf.start) || 0}% start, floor ${Number(s.ppf.floor) || 0}%).`;
      const outcome = proj.totalShortfall > 1
        ? ` Projected shortfall: ${formatINRCr(proj.totalShortfall)}.`
        : (proj.finalBalance > 1
          ? ` Projected ending corpus at ${proj.lastYear}: ${formatINRCr(proj.finalBalance)} (surplus under these sleeve paths).`
          : ` Ending corpus at ${proj.lastYear}: ₹0.`);
      planNote.innerHTML = `Balances are end-of-year values. SIP contributions occur monthly through ${proj.retirementYear - 1} and stop completely from ${proj.retirementYear}; from then on the plan only redeems. ${fdText} ${ppfText}${outcome}`;
    }
  }

  if (multiBody) {
    multiBody.innerHTML = proj && proj.retirementRows.length ? proj.retirementRows.map(row => `
      <tr class="hover:bg-slate-50/60">
        <td class="px-3 py-1.5 text-xs font-medium text-slate-700 whitespace-nowrap">${row.year}</td>
        <td class="px-2 py-1.5 text-right text-xs font-semibold text-emerald-700 tabular-nums whitespace-nowrap">${formatINR(row.swpMonthly)}</td>
        <td class="px-2 py-1.5 text-right text-xs text-slate-700 tabular-nums whitespace-nowrap" title="${formatINR(row.withdrawnThisYear)}">${formatINRCr(row.withdrawnThisYear)}</td>
        <td class="px-2 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap" title="${formatINR(row.withdrawalByAsset.mf)}">${formatINRCr(row.withdrawalByAsset.mf)}</td>
        <td class="px-2 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap" title="${formatINR(row.withdrawalByAsset.fd)}">${formatINRCr(row.withdrawalByAsset.fd)}</td>
        <td class="px-2 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap" title="${formatINR(row.withdrawalByAsset.ppf)}">${formatINRCr(row.withdrawalByAsset.ppf)}</td>
        <td class="px-2 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap" title="${formatINR(row.withdrawalByAsset.gold)}">${formatINRCr(row.withdrawalByAsset.gold)}</td>
        <td class="px-2 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap" title="${formatINR(row.withdrawalByAsset.reit)}">${formatINRCr(row.withdrawalByAsset.reit)}</td>
        <td class="px-3 py-1.5 text-right text-xs font-semibold text-slate-900 tabular-nums whitespace-nowrap" title="${formatINR(row.totalCorpus)}">${formatINRCr(row.totalCorpus)}</td>
      </tr>`).join('')
      : '<tr><td colspan="9" class="px-4 py-8 text-center text-xs text-slate-400">No retirement redemption years to display.</td></tr>';
  }

  if (multiNote) {
    if (!proj) {
      multiNote.textContent = '';
    } else if (proj.totalShortfall > 1) {
      multiNote.innerHTML = `Retirement withdrawals run from ${proj.retirementYear} to ${proj.lastYear} using <strong>${modeLabel}</strong>. Projected shortfall across the plan: <strong class="text-rose-700">${formatINRCr(proj.totalShortfall)}</strong> — the sources are exhausted before ${proj.lastYear}.`;
    } else {
      multiNote.innerHTML = `Retirement withdrawals run from ${proj.retirementYear} to ${proj.lastYear} using <strong>${modeLabel}</strong>. Total redeemed: <strong>${formatINRCr(proj.totalWithdrawn)}</strong>; projected corpus left at the end of ${proj.lastYear}: <strong>${formatINRCr(proj.finalBalance)}</strong>. Source columns show how each year's redemption is split; the final column is total corpus left across all sources.`;
    }
  }

  if (rateBody) {
    const pct = (v) => `${(Number(v) || 0).toFixed(2)}%`;
    rateBody.innerHTML = proj && proj.rows.length ? proj.rows.map(row => `
      <tr class="hover:bg-slate-50/60">
        <td class="px-3 py-1.5 text-xs font-medium text-slate-700 whitespace-nowrap">${row.year}</td>
        <td class="px-3 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap">${pct(row.mfRatePct)}</td>
        <td class="px-3 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap">${pct(row.fdGrossRatePct)}</td>
        <td class="px-3 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap">${pct(row.fdNetRatePct)}</td>
        <td class="px-3 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap">${pct(row.ppfRatePct)}</td>
        <td class="px-3 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap">${pct(row.goldRatePct)}</td>
        <td class="px-3 py-1.5 text-right text-xs text-slate-600 tabular-nums whitespace-nowrap">${pct(row.reitRatePct)}</td>
      </tr>`).join('')
      : '<tr><td colspan="7" class="px-4 py-8 text-center text-xs text-slate-400">Enter a valid retirement year and live-till year to see the yearly rate paths.</td></tr>';
  }
  if (rateNote) {
    const fdTerm = corpusIqFdTermYears(s);
    const fdDrop = ((Number(s.fd.bps) || 0) * fdTerm).toFixed(0);
    const fdRule = `FD is modelled as annual lump-sum ${fdTerm}-year term deposits (not a monthly SIP): each deposit locks its rate for ${fdTerm} years, then renews ${fdDrop} bps lower (floor ${Number(s.fd.floor) || 0}%); the FD columns show the new-deposit/renewal rate path and net applies the ${Number(s.fd.taxSlab) || 0}% tax slab.`;
    const ppfRule = s.ppf.mode === 'constant'
      ? 'PPF holds a constant rate.'
      : (s.ppf.mode === 'step5'
        ? `PPF steps down every 5 years (floor ${Number(s.ppf.floor) || 0}%).`
        : `PPF glides down ${Number(s.ppf.bps) || 0} bps/year (floor ${Number(s.ppf.floor) || 0}%).`);
    rateNote.textContent = proj ? `Rates used in each plan year from ${proj.currentYear} through ${proj.lastYear}. ${fdRule} ${ppfRule} Gold ${Number(s.goldAnnualRate) || 0}%/yr and REITs ${Number(s.reitAnnualRate) || 0}%/yr are constant user-editable CAGRs.` : '';
  }
}

// Copy a saved FIRE plan (expense, inflation, build/SWP returns, years) into
// the CorpusIQ settings. Records savedAt so auto-import only re-fires when a
// NEW target is saved — manual CorpusIQ edits are not clobbered.
function corpusIqImportFirePayload(saved) {
  // Older CorpusIQ saves stored the MF-only blended CAGR as preRetPct instead
  // of the total portfolio average return; don't reuse that as a target.
  const legacyCorpusIq = saved.sipSource === 'corpusiq' && saved.calcVersion !== FIRE_CALC_VERSION;
  return {
    inflationPct: Number(saved.inflationPct) || 6,
    fire: {
      monthlyExpense: Number(saved.monthlyExpense) || 0,
      retirementYear: Number(saved.retirementYear) || corpusIqDefaults().fire.retirementYear,
      endYear: Number(saved.endYear) || corpusIqDefaults().fire.endYear,
      otherMonthlyIncome: Number(saved.otherMonthlyIncome) || 0,
      postRetPct: Number(saved.postRetPct) || 0,
      avgBuildReturnPct: legacyCorpusIq ? null : (Number(saved.preRetPct) || null),
      importedSavedAt: saved.savedAt || null
    }
  };
}

function maybeAutoImportFireTarget() {
  const saved = loadFirePlan();
  if (!saved || !(saved.corpusNeeded > 0) || !saved.savedAt) return;
  const s = loadCorpusIqSettings();
  if (s.fire.importedSavedAt === saved.savedAt) return;
  saveCorpusIqSettings(corpusIqImportFirePayload(saved));
}

function importSavedFireTarget() {
  const saved = loadFirePlan();
  if (!saved || !(saved.corpusNeeded > 0)) { showToast('No saved FIRE target yet — set one on the FIRE tab first.', 'error'); return; }
  saveCorpusIqSettings(corpusIqImportFirePayload(saved));
  renderCorpusIqTab();
  showToast('Saved FIRE target loaded into CorpusIQ inputs.', 'success');
}

function applyCorpusIqSuggestion() {
  const sug = cqLastSuggestion;
  if (!sug || !(sug.monthlySip > 0)) { showToast('Nothing to apply yet — enter FIRE inputs first.', 'error'); return; }
  const sip = {};
  for (const k of CQ_SIP_KEYS) sip[k] = Math.round(sug.monthlySip * (Number(sug.allocation[k]) || 0) / 100);
  const patch = { sip, mfCategories: sug.mfCategories };
  // Keep the legacy stepUpPct alias aligned with the plan's effective step-up.
  patch.stepUpPct = sug.sipStepUpPct != null ? sug.sipStepUpPct : Number(loadCorpusIqSettings().inflationPct) || 0;
  saveCorpusIqSettings(patch);
  renderCorpusIqTab();
  showToast(`Applied ${sug.tier} suggestion: ${formatINR(sug.monthlySip)}/mo SIP across ${CQ_SIP_KEYS.length} sleeves.`, 'success');
}

function saveCorpusIqFireTarget() {
  const s = loadCorpusIqSettings();
  const f = s.fire;
  const { plan, yearsToRetire, suggestion } = corpusIqFireSolve(s);
  if (!(plan.corpusNeeded > 0)) { showToast('Enter a monthly expense and valid years first.', 'error'); return; }
  if (yearsToRetire < 1) { showToast('Retirement year must be after the current year.', 'error'); return; }
  const payload = {
    ...plan,
    monthlyExpense: f.monthlyExpense,
    inflationPct: s.inflationPct,
    otherMonthlyIncome: f.otherMonthlyIncome,
    postRetPct: f.postRetPct,
    // Preserve the FIRE build return used to size the SIP (or the suggested
    // portfolio return when there was no saved FIRE rate), not MF-only CAGR.
    preRetPct: suggestion.buildReturnPct,
    sipNeeded: suggestion.monthlySip,
    sipSource: 'corpusiq',
    calcVersion: FIRE_CALC_VERSION,
    savedAt: new Date().toISOString()
  };
  try { localStorage.setItem(STORAGE_KEYS.firePlan, JSON.stringify(payload)); } catch { /* storage blocked */ }
  renderCorpusIqFire(s);
  showToast(`FIRE target set via CorpusIQ: ${formatINRCr(plan.corpusNeeded)} needed; SIP ${formatINR(suggestion.monthlySip)}/mo.`, 'success');
}

function corpusIqOnInput(id, apply) {
  const el = $(id);
  if (!el) return;
  el.addEventListener('input', () => {
    const v = el.type === 'number' ? numOr(el.value, undefined) : el.value;
    apply(v);
    renderCorpusIqResults();
  });
  el.addEventListener('change', () => { apply(el.type === 'number' ? numOr(el.value, undefined) : el.value); });
}

function bindCorpusIqEvents() {
  corpusIqOnInput('cq-gold-return', v => saveCorpusIqSettings({ goldAnnualRate: numOr(v, 0) }));
  corpusIqOnInput('cq-reit-return', v => saveCorpusIqSettings({ reitAnnualRate: numOr(v, 0) }));
  corpusIqOnInput('cq-inflation', v => saveCorpusIqSettings({ inflationPct: numOr(v, 0) }));
  corpusIqOnInput('cq-stepup', v => saveCorpusIqSettings({ sipStepUpPct: Math.max(0, Math.min(100, numOr(v, 0))) }));
  const stepUpEnabled = $('cq-stepup-enabled');
  if (stepUpEnabled) stepUpEnabled.addEventListener('change', () => {
    saveCorpusIqSettings({ sipStepUpEnabled: stepUpEnabled.checked });
    renderCorpusIqResults();
  });
  const path = (group, key, id) => corpusIqOnInput(id, v => saveCorpusIqSettings({ [group]: { [key]: group === 'fd' && key === 'taxSlab' ? numOr(v, 30) : (id.includes('mode') ? v : numOr(v, 0)) } }));
  path('ppf', 'mode', 'cq-ppf-mode'); path('ppf', 'start', 'cq-ppf-start'); path('ppf', 'floor', 'cq-ppf-floor');
  path('fd', 'mode', 'cq-fd-mode'); path('fd', 'start', 'cq-fd-start'); path('fd', 'floor', 'cq-fd-floor'); path('fd', 'taxSlab', 'cq-fd-tax');
  for (const [group, id] of [['ppf', 'cq-ppf-bps'], ['fd', 'cq-fd-bps']]) {
    const el = $(id);
    if (el) el.addEventListener('input', () => {
      saveCorpusIqSettings({ [group]: { bps: numOr(el.value, 0) } });
      renderCorpusIqResults();
    });
  }
  const fireNum = (key, id) => corpusIqOnInput(id, v => saveCorpusIqSettings({ fire: { [key]: numOr(v, 0) } }));
  fireNum('monthlyExpense', 'cq-fire-expense'); fireNum('retirementYear', 'cq-fire-retire');
  fireNum('endYear', 'cq-fire-end'); fireNum('otherMonthlyIncome', 'cq-fire-other');
  fireNum('postRetPct', 'cq-fire-postret');

  const wmode = $('cq-withdraw-mode');
  if (wmode) wmode.addEventListener('change', () => {
    saveCorpusIqSettings({ withdrawalMode: wmode.value === 'waterfall' ? 'waterfall' : 'pro-rata' });
    renderCorpusIqResults();
  });
  const smode = $('cq-sizing-mode');
  if (smode) smode.addEventListener('change', () => {
    const value = smode.value === 'fire' || smode.value === 'exact' ? smode.value : 'auto';
    saveCorpusIqSettings({ sizingMode: value });
    renderCorpusIqResults();
  });
  const reset = $('btn-cq-mf-reset');
  if (reset) reset.addEventListener('click', () => {
    saveCorpusIqSettings({ mfCategories: corpusIqDefaults().mfCategories });
    renderCorpusIqTab();
  });
  const save = $('btn-cq-fire-save');
  if (save) save.addEventListener('click', saveCorpusIqFireTarget);
  const imp = $('btn-cq-fire-import');
  if (imp) imp.addEventListener('click', importSavedFireTarget);
  const apply = $('btn-cq-fire-apply');
  if (apply) apply.addEventListener('click', applyCorpusIqSuggestion);
}

// ---------- TAB 5: INVESTMENTS ------------------------------------------------------
const ASSET_PHASES = ['Pre-Marriage', 'Post-Marriage', 'Real Estate'];
const REQUIRED_ASSET_CATEGORIES = [STOCK_PORTFOLIO_CATEGORY, 'Mutual Funds', 'PPF', 'EPF'];
// Categories whose rows are transaction ledgers (contributions / interest
// credits) rather than holdings — they collapse to "1 account" in counts and
// render an account panel with editable transaction sub-rows.
const TXN_LEDGER_CATEGORIES = new Set(['PPF']);
const phaseExpandKey = (phase) => `phase::${phase}`;
const categoryExpandKey = (phase, category) => `phase::${phase}::category::${category}`;
const ownerExpandKey = (phase, category, owner) => `phase::${phase}::category::${category}::owner::${owner}`;
// Post-Marriage categories always show these two owner nodes first; any other
// owners present in the data are appended after them.
const ASSET_OWNER_ORDER = ['Dheeraj', 'Lasya'];
const rowOwnerName = (r) => String((r && r.owner) || '').trim() || 'Unassigned';
const assetCategoryLabel = (category) => portfolioCategoryLabel(category) || category || '—';

function onInvestmentPhaseChange() {
  const phaseEl = $('inv-phase');
  const typeEl = $('inv-type');
  const categoryEl = $('inv-category');
  if (!phaseEl || !typeEl) return;
  if (phaseEl.value === 'Real Estate') {
    if (categoryEl) {
      ensureSelectOption(categoryEl, 'Real Estate');
      categoryEl.value = 'Real Estate';
    }
    typeEl.value = 'Buy';
  } else if (phaseEl.value === 'Pre-Marriage') {
    typeEl.value = 'Existing Holding';
  } else if (typeEl.value === 'Existing Holding' || typeEl.value === 'Buy') {
    typeEl.value = 'SIP';
  }
}

function togglePortfolio(key) {
  if (state.expandedPortfolios.has(key)) state.expandedPortfolios.delete(key);
  else state.expandedPortfolios.add(key);
  if (String(key).startsWith('plangoal::')) renderFuturePlansTab();
  else renderInvestmentsTab();
}

function onInvestmentSearchInput() {
  const q = ($('inv-search').value || '').trim();
  if (q) {
    // Auto-expand phases and categories while searching so matching holdings are visible.
    state.investments.forEach(r => {
      const phase = investmentPhase(r);
      state.expandedPortfolios.add(phaseExpandKey(phase));
      if (r.category) {
        state.expandedPortfolios.add(categoryExpandKey(phase, r.category));
        if (phase === 'Post-Marriage') state.expandedPortfolios.add(ownerExpandKey(phase, r.category, rowOwnerName(r)));
      }
    });
  }
  renderInvestmentsTab();
}

function renderInvestmentsTab() {
  const all = state.investments;
  const sumInvested = (rows) => rows.reduce((s, r) => s + Number(r.invested || 0), 0);
  const sumCurrent = (rows) => rows.reduce((s, r) => s + Number(r.current || 0), 0);

  // KPI strip — total assets = Post-Marriage + Real Estate (Pre-Marriage rows
  // are mirrors of the same holdings, shown separately as a benchmark).
  const preRows = all.filter(r => investmentPhase(r) === 'Pre-Marriage');
  const postRows = all.filter(r => investmentPhase(r) === 'Post-Marriage');
  const realEstateRows = all.filter(r => investmentPhase(r) === 'Real Estate');
  const totalCurrentAll = sumCurrent(postRows) + sumCurrent(realEstateRows);
  const totalInvestedAll = sumInvested(postRows) + sumInvested(realEstateRows);
  const isTxnLedgerRow = (r) => TXN_LEDGER_CATEGORIES.has(r.category);
  const displayHoldingCount = (rows) => {
    const txnCats = new Set();
    let n = 0;
    rows.forEach(r => { if (isTxnLedgerRow(r)) txnCats.add(r.category); else n++; });
    return n + txnCats.size;
  };
  const assetHoldingCount = displayHoldingCount(postRows) + displayHoldingCount(realEstateRows);
  const overallGain = totalCurrentAll - totalInvestedAll;
  const overallPct = totalInvestedAll > 0 ? (overallGain / totalInvestedAll) * 100 : 0;
  const preInv = sumInvested(preRows), preCurr = sumCurrent(preRows);
  const postInv = sumInvested(postRows), postCurr = sumCurrent(postRows);

  const invKpi = (label, value, sub, colorClass) => `
    <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm">
      <p class="text-xs font-medium text-slate-500 uppercase tracking-wide">${label}</p>
      <p class="mt-2 text-xl font-bold ${colorClass} tabular-nums">${value}</p>
      <p class="mt-1 text-xs text-slate-500">${sub}</p>
    </div>`;
  const kpiHost = $('investment-kpi-cards');
  if (kpiHost) {
    kpiHost.innerHTML =
      invKpi('Total Assets', formatINR(totalCurrentAll), `${assetHoldingCount} holding${assetHoldingCount === 1 ? '' : 's'} • Post-Marriage + Real Estate • Invested ${formatINR(totalInvestedAll)}`, 'text-slate-900') +
      invKpi('Pre-Marriage Benchmark', formatINR(preCurr), `${displayHoldingCount(preRows)} holding${displayHoldingCount(preRows) === 1 ? '' : 's'} • Invested ${formatINR(preInv)} • benchmark only`, 'text-amber-600') +
      invKpi('Post-Marriage Assets', formatINR(postCurr), `${displayHoldingCount(postRows)} holding${displayHoldingCount(postRows) === 1 ? '' : 's'} • Invested ${formatINR(postInv)}`, 'text-sky-600') +
      invKpi('Overall Gain / Loss', `${overallGain >= 0 ? '+' : ''}${formatINR(overallGain)}`, `${overallGain >= 0 ? '+' : ''}${overallPct.toFixed(1)}% on invested`, overallGain >= 0 ? 'text-emerald-600' : 'text-rose-600');
  }

  const qRaw = ($('inv-search').value || '').trim();
  const q = qRaw.toLowerCase();
  const fPhase = $('inv-filter-phase').value;
  const fOwner = $('inv-filter-owner').value;
  const fCat = $('inv-filter-category').value;
  const fMonth = $('inv-filter-month').value;

  const rowMatchesQuery = (r) => {
    if (!q) return true;
    const fields = [r.asset, r.platform, r.category, r.type, r.notes, investmentPhase(r), r.owner];
    if (fields.some(v => String(v || '').toLowerCase().includes(q))) return true;
    // Also allow searching by the synthetic portfolio name ("Pre-Marriage – Stocks").
    return isPortfolioRow(r) && portfolioLabel(r).toLowerCase().includes(q);
  };

  const filtered = all.filter(r =>
    (!fPhase || investmentPhase(r) === fPhase) &&
    (!fOwner || r.owner === fOwner) &&
    (!fCat || r.category === fCat) &&
    (!fMonth || getMonthKey(r.date) === fMonth) &&
    rowMatchesQuery(r)
  );

  // Summary cards reflect the real portfolio only — Pre-Marriage rows are a
  // benchmark snapshot of the same holdings, so counting them would double-count.
  const portfolioFiltered = fPhase === 'Pre-Marriage'
    ? filtered
    : filtered.filter(r => investmentPhase(r) !== 'Pre-Marriage');
  const totalCurr = sumCurrent(portfolioFiltered);
  $('investment-summary-cards').innerHTML =
    renderBreakdownCard('By CorpusIQ Category (Current Value)', groupSum(portfolioFiltered, r => r.category, r => r.current), totalCurr, 'bg-indigo-600') +
    renderBreakdownCard('By Phase / Bucket (Current Value)', groupSum(portfolioFiltered, r => investmentPhase(r), r => r.current), totalCurr, 'bg-amber-500') +
    renderBreakdownCard('By Owner (Current Value)', groupSum(portfolioFiltered, r => r.owner, r => r.current), totalCurr, 'bg-emerald-600');

  const phaseBadge = (phase) => phase === 'Pre-Marriage'
    ? 'bg-amber-50 text-amber-700'
    : phase === 'Real Estate'
      ? 'bg-teal-50 text-teal-700'
      : 'bg-sky-50 text-sky-700';

  const INV_MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const compactInvDate = (val) => {
    const s = String(val || '').trim();
    if (!s) return '—';
    let d = null;
    const iso = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
    if (iso) {
      d = new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
    } else {
      const ms = Date.parse(s);
      if (!isNaN(ms)) d = new Date(ms);
    }
    if (!d || isNaN(d.getTime())) return s;
    return `${String(d.getDate()).padStart(2, '0')} ${INV_MONTHS[d.getMonth()]} ${String(d.getFullYear()).slice(-2)}`;
  };
  const invActor = (val) => {
    const s = String(val || '').trim();
    if (!s) return '—';
    if (/saidheerajgummadi@gmail\.com/i.test(s) || /^dheeraj$/i.test(s)) return 'Dheeraj';
    if (/lasyagogineni26@gmail\.com/i.test(s) || /^lasya$/i.test(s)) return 'Lasya';
    return s.includes('@') ? s.split('@')[0] : s;
  };
  const invChevron = (expanded) => `<svg class="w-3.5 h-3.5 transition-transform ${expanded ? 'rotate-90' : ''}" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24" aria-hidden="true"><path stroke-linecap="round" stroke-linejoin="round" d="M9 5l7 7-7 7" /></svg>`;
  const invPhaseBadge = (phase) => `<span class="inline-flex px-1.5 py-px rounded-full text-[9px] font-semibold ${phaseBadge(phase)}">${escapeHtml(phase)}</span>`;
  const invSubText = (text) => text ? `<span class="text-[10px] text-slate-400">${escapeHtml(text)}</span>` : '';

  const invDateCell = (date, label = '') => `<td class="px-2 py-2 text-[11px] text-slate-600 whitespace-nowrap"${label ? ` title="${escapeHtml(label)}"` : ''}>${escapeHtml(compactInvDate(date))}</td>`;
  const invAssetCell = ({ title, subtitleHtml, expandKey = null, expanded = false, expandLabel = '', indent = 0 }) => {
    const titleClass = 'font-medium text-slate-900 text-[11.5px] leading-tight whitespace-nowrap';
    const titleHtml = expandKey
      ? `<button type="button" data-action="toggle-portfolio" data-key="${escapeHtml(expandKey)}" aria-expanded="${expanded}" class="${titleClass} hover:text-indigo-700 text-left">${escapeHtml(title)}</button>`
      : `<span class="${titleClass}">${escapeHtml(title)}</span>`;
    const chevronHtml = expandKey
      ? `<button type="button" data-action="toggle-portfolio" data-key="${escapeHtml(expandKey)}" aria-expanded="${expanded}" aria-label="${expanded ? 'Collapse' : 'Expand'} ${escapeHtml(expandLabel || title)}" title="${expanded ? 'Collapse' : 'Expand'} ${escapeHtml(expandLabel || title)}" class="inline-flex items-center justify-center w-5 h-5 rounded text-indigo-600 hover:bg-indigo-50 transition shrink-0">${invChevron(expanded)}</button>`
      : '';
    // Indent nested levels so sub-nodes (category → owner → holdings) are
    // visually stepped in from their parents.
    const padPx = indent * 16;
    return `<td class="px-2 py-2">
      <div class="flex items-center gap-1"${padPx ? ` style="padding-left:${padPx}px"` : ''}>
        ${chevronHtml}
        <div class="min-w-0">
          ${titleHtml}
          <div class="flex flex-wrap items-center gap-x-1 mt-0.5 leading-tight">${subtitleHtml}</div>
        </div>
      </div>
    </td>`;
  };
  const invOwnerCell = (owner) => `<td class="px-2 py-2 whitespace-nowrap"><span class="inline-flex px-1.5 py-0.5 rounded-full text-[10px] font-medium bg-slate-100 text-slate-700">${escapeHtml(owner || '—')}</span></td>`;
  const invCategoryCell = (category) => `<td class="px-2 py-2 whitespace-nowrap"><span class="inline-flex px-1.5 py-0.5 rounded-full text-[10px] font-medium bg-indigo-50 text-indigo-700 max-w-[5rem] truncate" title="${escapeHtml(category || '')}">${escapeHtml(category || '—')}</span></td>`;
  const invTypeCell = (type) => `<td class="px-2 py-2 text-[11px] text-slate-600 whitespace-nowrap">${escapeHtml(type || '—')}</td>`;
  const invAmountCell = (amount, strong = false) => `<td class="px-2 py-2 text-right tabular-nums ${strong ? 'font-semibold text-slate-900' : 'text-slate-700'} text-[11px] whitespace-nowrap">${formatINR(amount)}</td>`;
  const invGainCell = (gain, pct) => {
    const pos = gain >= 0;
    return `<td class="px-2 py-2 text-right tabular-nums text-[11px] font-semibold whitespace-nowrap ${pos ? 'text-emerald-600' : 'text-rose-600'}">${pos ? '+' : '-'}${formatINR(Math.abs(gain))} <span class="text-[10px] font-normal">(${pos ? '+' : '-'}${Math.abs(pct).toFixed(1)}%)</span></td>`;
  };
  const invUpdatedCell = (r) => {
    const rawAt = r && r.updatedAt;
    const fullAt = rawAt ? formatUpdatedAt(rawAt) : '—';
    const shortAt = rawAt ? compactInvDate(rawAt) : '—';
    return `<td class="px-2 py-2 text-[11px] text-slate-500 whitespace-nowrap leading-tight" title="${escapeHtml(fullAt)}">
      <div class="font-medium text-slate-600">${escapeHtml(invActor(r && r.updatedBy))}</div>
      <div class="text-[10px] text-slate-400">${escapeHtml(shortAt)}</div>
    </td>`;
  };
  const invActionButtons = (id) => `
    <span class="inline-flex items-center justify-end gap-0.5">
      <button type="button" data-action="edit" data-type="investment" data-id="${escapeHtml(id)}" title="Edit entry" aria-label="Edit entry" class="inline-flex items-center justify-center w-6 h-6 rounded-md text-slate-400 hover:text-indigo-600 hover:bg-indigo-50 transition">
        <svg class="w-3.5 h-3.5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24" aria-hidden="true"><path stroke-linecap="round" stroke-linejoin="round" d="M11 5H6a2 2 0 00-2 2v11a2 2 0 002 2h11a2 2 0 002-2v-5m-1.414-9.414a2 2 0 112.828 2.828L11.828 15H9v-2.828l8.586-8.586z" /></svg>
      </button>
      <button type="button" data-action="delete" data-type="investment" data-id="${escapeHtml(id)}" title="Delete entry" aria-label="Delete entry" class="inline-flex items-center justify-center w-6 h-6 rounded-md text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition">
        <svg class="w-3.5 h-3.5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24" aria-hidden="true"><path stroke-linecap="round" stroke-linejoin="round" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6m1-10V4a1 1 0 00-1-1h-4a1 1 0 00-1 1v3M4 7h16" /></svg>
      </button>
    </span>`;
  const invActionsCell = (id) => `<td class="px-2 py-2 text-right whitespace-nowrap">${invActionButtons(id)}</td>`;
  const invAddButton = (phase, category = '', owner = '') => `
    <button type="button" data-action="add-investment" data-phase="${escapeHtml(phase)}"${category ? ` data-category="${escapeHtml(category)}"` : ''}${owner ? ` data-owner="${escapeHtml(owner)}"` : ''} title="${category ? `Add ${escapeHtml(assetCategoryLabel(category))} asset` : `Add asset to ${escapeHtml(phase)}`}" class="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded-md text-[10px] font-semibold text-indigo-600 hover:text-indigo-800 hover:bg-indigo-50 border border-indigo-200 whitespace-nowrap">
      <span aria-hidden="true">+</span><span>Add</span>
    </button>`;

  const renderStandardRow = (r, { indent = 0 } = {}) => {
    const phase = investmentPhase(r);
    const gain = Number(r.current || 0) - Number(r.invested || 0);
    const pct = Number(r.invested) > 0 ? (gain / Number(r.invested)) * 100 : 0;
    return `
      <tr class="hover:bg-slate-50 transition">
        ${invDateCell(r.date)}
        ${invAssetCell({ title: r.asset, subtitleHtml: `${invPhaseBadge(phase)}${invSubText(r.platform)}`, indent })}
        ${invOwnerCell(r.owner)}
        ${invCategoryCell(r.category)}
        ${invTypeCell(r.type)}
        ${invAmountCell(r.invested)}
        ${invAmountCell(r.current, true)}
        ${invGainCell(gain, pct)}
        ${invUpdatedCell(r)}
        ${invActionsCell(r.id)}
      </tr>
    `;
  };

  const renderPortfolioDetailPanel = (rows, category, phase) => {
    const first = rows[0] || null;
    const resolvedCategory = category || (first && first.category) || '';
    const isStocks = String(resolvedCategory) === STOCK_PORTFOLIO_CATEGORY;
    const phaseLabel = phase || (first ? investmentPhase(first) : '');
    const label = `${phaseLabel} – ${assetCategoryLabel(resolvedCategory)} — ${rows.length} ${isStocks ? 'stock ' : ''}holding${rows.length === 1 ? '' : 's'}`;
    const idSafe = `${phaseLabel}-${resolvedCategory}`.replace(/[^a-z0-9]+/gi, '-').toLowerCase();
    const invested = sumInvested(rows);
    const current = sumCurrent(rows);
    const gain = current - invested;
    const pct = invested > 0 ? (gain / invested) * 100 : 0;
    const pos = gain >= 0;

    const dates = [...new Set(rows.map(r => r.date).filter(Boolean))].sort();
    const latestDate = dates.length ? dates[dates.length - 1] : '';
    const dateRange = dates.length <= 1 ? compactInvDate(latestDate) : `${compactInvDate(dates[0])} → ${compactInvDate(latestDate)}`;
    const sourceLabel = [...new Set(rows.map(r => String(r.platform || '').trim()).filter(Boolean))].join(', ') || '—';

    const detailNameCell = (name) => `<td class="px-2 py-1.5 text-[11px] font-medium text-slate-900 whitespace-nowrap"><div class="max-w-[200px] xl:max-w-[280px] truncate" title="${escapeHtml(name)}">${escapeHtml(name)}</div></td>`;
    const detailNumCell = (value, cls = 'text-slate-700') => `<td class="px-2 py-1.5 text-right tabular-nums text-[11px] whitespace-nowrap ${cls}">${value}</td>`;

    const detailRows = rows.length ? (isStocks ? rows.map(child => {
      const meta = parseStockMeta(child.notes);
      const qty = meta.qty;
      const inv = Number(child.invested || 0);
      const cur = Number(child.current || 0);
      const avg = meta.avg != null ? meta.avg : (qty && qty > 0 ? inv / qty : null);
      const ltp = meta.ltp != null ? meta.ltp : (qty && qty > 0 ? cur / qty : null);
      // Prefer the imported portfolio's exact P&L / P&L % when present in Notes;
      // otherwise derive them from invested vs. current value.
      const g = meta.pnl != null ? meta.pnl : (cur - inv);
      const gp = meta.pnlPct != null ? meta.pnlPct : (inv > 0 ? ((cur - inv) / inv) * 100 : 0);
      const ok = g >= 0;
      return `
        <tr class="hover:bg-slate-50 transition">
          ${detailNameCell(child.asset)}
          ${detailNumCell(qty != null ? formatQty(qty) : '—')}
          ${detailNumCell(avg != null ? formatINR2(avg) : '—')}
          ${detailNumCell(ltp != null ? formatINR2(ltp) : '—')}
          ${detailNumCell(formatINR(inv))}
          ${detailNumCell(formatINR(cur), 'font-semibold text-slate-900')}
          ${detailNumCell(`${ok ? '+' : '-'}${formatINR2(Math.abs(g))}`, `font-semibold ${ok ? 'text-emerald-600' : 'text-rose-600'}`)}
          ${detailNumCell(`${ok ? '+' : '-'}${Math.abs(gp).toFixed(2)}%`, 'text-slate-600')}
          <td class="px-2 py-1.5 text-right whitespace-nowrap">${invActionButtons(child.id)}</td>
        </tr>`;
    }) : rows.map(child => {
      const meta = parseFundMeta(child.notes);
      const inv = Number(child.invested || 0);
      const cur = Number(child.current || 0);
      const g = cur - inv;
      const gp = inv > 0 ? (g / inv) * 100 : 0;
      const ok = g >= 0;
      const navCell = meta.nav != null
        ? `${formatINR2(meta.nav)}${meta.navDate ? `<span class="text-[10px] text-slate-400"> • ${escapeHtml(compactInvDate(meta.navDate))}</span>` : ''}`
        : '—';
      return `
        <tr class="hover:bg-slate-50 transition">
          ${detailNameCell(child.asset)}
          <td class="px-2 py-1.5 text-right tabular-nums text-[11px] text-slate-600 whitespace-nowrap"${meta.folio ? ` title="${escapeHtml(meta.folio)}"` : ''}>${meta.folio ? escapeHtml(meta.folio) : '—'}</td>
          ${detailNumCell(meta.units != null ? formatQty(meta.units) : '—')}
          ${detailNumCell(navCell)}
          ${detailNumCell(formatINR(inv))}
          ${detailNumCell(formatINR(cur), 'font-semibold text-slate-900')}
          ${detailNumCell(`${ok ? '+' : '-'}${formatINR2(Math.abs(g))}`, `font-semibold ${ok ? 'text-emerald-600' : 'text-rose-600'}`)}
          ${detailNumCell(`${ok ? '+' : '-'}${Math.abs(gp).toFixed(2)}%`, 'text-slate-600')}
          <td class="px-2 py-1.5 text-right whitespace-nowrap">${invActionButtons(child.id)}</td>
        </tr>`;
    })).join('') : `<tr><td colspan="9" class="px-2 py-3 text-center text-[11px] text-slate-400">No holdings in this category yet — click + Add to create one.</td></tr>`;

    return `
      <div id="portfolio-${idSafe}" class="rounded-lg border border-slate-200 bg-white overflow-hidden shadow-sm">
        <div class="px-2.5 py-1.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between gap-2 text-[10px] text-slate-500">
          <span class="font-semibold text-slate-700 whitespace-nowrap truncate">${escapeHtml(label)}</span>
          <span class="whitespace-nowrap truncate" title="Source: ${escapeHtml(sourceLabel)} • Snapshot: ${escapeHtml(dateRange)}">Source: ${escapeHtml(sourceLabel)} • Snapshot: ${escapeHtml(dateRange)}</span>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-left text-[11px]">
            <thead class="bg-slate-50 text-[10px] font-semibold text-slate-500 uppercase tracking-wide border-b border-slate-200">
              <tr>
                ${isStocks
                  ? `<th class="px-2 py-1.5 whitespace-nowrap">Stock</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Qty</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Avg Cost</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">LTP</th>`
                  : `<th class="px-2 py-1.5 whitespace-nowrap">Scheme</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Folio</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Units</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">NAV</th>`}
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Invested</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Current</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">P&amp;L</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">P&amp;L %</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Actions</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-100">${detailRows}</tbody>
            <tfoot class="bg-slate-50 border-t border-slate-200 font-semibold text-slate-800 text-[11px]">
              <tr>
                <td class="px-2 py-1.5 whitespace-nowrap" colspan="4">Total — ${rows.length} holding${rows.length === 1 ? '' : 's'}</td>
                <td class="px-2 py-1.5 text-right tabular-nums whitespace-nowrap">${formatINR(invested)}</td>
                <td class="px-2 py-1.5 text-right tabular-nums whitespace-nowrap">${formatINR(current)}</td>
                <td class="px-2 py-1.5 text-right tabular-nums whitespace-nowrap ${pos ? 'text-emerald-600' : 'text-rose-600'}">${pos ? '+' : '-'}${formatINR2(Math.abs(gain))}</td>
                <td class="px-2 py-1.5 text-right tabular-nums whitespace-nowrap ${pos ? 'text-emerald-600' : 'text-rose-600'}">${pos ? '+' : '-'}${Math.abs(pct).toFixed(2)}%</td>
                <td class="px-2 py-1.5"></td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>`;
  };

  // Transaction-ledger categories (PPF): the category expands to a single
  // account row — owner, invested, current — with every contribution / interest
  // credit as an editable sub-row underneath.
  const renderTxnLedgerPanel = (rows, phase, category, owner = '') => {
    const invested = sumInvested(rows);
    const current = sumCurrent(rows);
    const gain = current - invested;
    const pct = invested > 0 ? (gain / invested) * 100 : 0;
    const pos = gain >= 0;
    const owners = [...new Set(rows.map(r => r.owner).filter(Boolean))];
    const ownerText = owner || (owners.length <= 1 ? (owners[0] || '—') : `${owners.length} owners`);
    const ownerPreset = owner && owner !== 'Unassigned' ? owner : '';
    const label = assetCategoryLabel(category);
    const acctNo = (() => {
      const m = /A\/c\s*(\d+)/i.exec(String((rows[0] && rows[0].platform) || ''));
      return m ? m[1] : '';
    })();
    const dates = rows.map(r => r.date).filter(Boolean).sort();
    const range = dates.length > 1
      ? `${compactInvDate(dates[0])} → ${compactInvDate(dates[dates.length - 1])}`
      : (dates[0] ? compactInvDate(dates[0]) : '—');

    const txnKind = (r) => (/interest/i.test(String(r.type || '')) || /interest credit/i.test(String(r.notes || '')))
      ? 'Interest credit' : 'Deposit';
    const txnDetail = (r) => {
      const parts = String(r.platform || '').split('•').map(s => s.trim()).filter(Boolean);
      const chan = parts.length > 1 ? parts[parts.length - 1] : (parts[0] || '—');
      const bal = /balance after txn\s*₹?([\d,]+)/i.exec(String(r.notes || ''));
      return `${chan}${bal ? ` • bal ${formatINR(Number(bal[1].replace(/,/g, '')))}` : ''}`;
    };
    const numCell = (value, cls = 'text-slate-700') => `<td class="px-2 py-1.5 text-right tabular-nums text-[11px] whitespace-nowrap ${cls}">${value}</td>`;

    const txnRows = rows.slice().sort((a, b) => String(a.date).localeCompare(String(b.date))).map(r => {
      const kind = txnKind(r);
      const g = Number(r.current || 0) - Number(r.invested || 0);
      const gp = Number(r.invested) > 0 ? (g / Number(r.invested)) * 100 : 0;
      const ok = g >= 0;
      const invVal = Number(r.invested) || 0;
      return `
        <tr class="hover:bg-slate-50 transition">
          <td class="px-2 py-1.5 font-medium text-slate-900 whitespace-nowrap">${escapeHtml(kind)}</td>
          <td class="px-2 py-1.5 text-slate-600 whitespace-nowrap">${escapeHtml(compactInvDate(r.date))}</td>
          <td class="px-2 py-1.5 text-slate-600 whitespace-nowrap">${escapeHtml(txnDetail(r))}</td>
          ${numCell(invVal > 0 ? formatINR(invVal) : '—')}
          ${numCell(formatINR(r.current), 'font-semibold text-slate-900')}
          ${numCell(`${ok ? '+' : '-'}${formatINR(Math.abs(g))} <span class="text-[10px] font-normal">(${ok ? '+' : '-'}${Math.abs(gp).toFixed(1)}%)</span>`, `font-semibold ${ok ? 'text-emerald-600' : 'text-rose-600'}`)}
          <td class="px-2 py-1.5 text-right whitespace-nowrap">${invActionButtons(r.id)}</td>
        </tr>`;
    }).join('');

    const phaseAttr = escapeHtml(phase);
    const catAttr = escapeHtml(category);
    return `
      <div class="rounded-lg border border-slate-200 bg-white overflow-hidden shadow-sm">
        <div class="px-2.5 py-1.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between gap-2 text-[10px] text-slate-500">
          <span class="font-semibold text-slate-700 whitespace-nowrap truncate">${escapeHtml(label)} account${acctNo ? ` • A/c ${escapeHtml(acctNo)}` : ''} — ${rows.length} transaction${rows.length === 1 ? '' : 's'}</span>
          <span class="whitespace-nowrap truncate" title="Statement ${escapeHtml(range)}">${escapeHtml(range)}</span>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-left text-[11px]">
            <thead class="bg-slate-50 text-[10px] font-semibold text-slate-500 uppercase tracking-wide border-b border-slate-200">
              <tr>
                <th class="px-2 py-1.5 whitespace-nowrap">Transaction</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Date</th>
                <th class="px-2 py-1.5 whitespace-nowrap">Details</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Invested</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Current</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">P&amp;L</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Actions</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-100">
              <tr class="bg-indigo-50/40 font-semibold text-slate-800">
                <td class="px-2 py-1.5 whitespace-nowrap">${escapeHtml(label)} — ${escapeHtml(ownerText)}</td>
                <td class="px-2 py-1.5 text-right tabular-nums whitespace-nowrap">${escapeHtml(range)}</td>
                <td class="px-2 py-1.5 text-slate-500 whitespace-nowrap">Account holding</td>
                ${numCell(formatINR(invested), 'font-semibold text-slate-900')}
                ${numCell(formatINR(current), 'font-semibold text-slate-900')}
                ${numCell(`${pos ? '+' : '-'}${formatINR(Math.abs(gain))} <span class="text-[10px] font-normal">(${pos ? '+' : '-'}${Math.abs(pct).toFixed(1)}%)</span>`, `font-semibold ${pos ? 'text-emerald-600' : 'text-rose-600'}`)}
                <td class="px-2 py-1.5"></td>
              </tr>
              ${txnRows || `<tr><td colspan="7" class="px-2 py-3 text-center text-[11px] text-slate-400">No transactions yet — add the first one below.</td></tr>`}
            </tbody>
            <tfoot class="bg-slate-50 border-t border-slate-200">
              <tr>
                <td colspan="7" class="px-2 py-2 text-right">
                  <button type="button" data-action="add-investment" data-phase="${phaseAttr}" data-category="${catAttr}" data-invtype="Buy"${ownerPreset ? ` data-owner="${escapeHtml(ownerPreset)}"` : ''} data-asset="${escapeHtml(label)}" data-platform="${escapeHtml(acctNo ? `SBI PPF • A/c ${acctNo}` : 'SBI PPF')}" class="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-[11px] font-semibold text-indigo-600 hover:text-indigo-800 hover:bg-indigo-50 border border-indigo-200 transition">
                    <span aria-hidden="true">+</span><span>Add transaction</span>
                  </button>
                  <span class="ml-2 text-[10px] text-slate-400">Deposits: enter amount in both Invested &amp; Current • Interest credits: Invested 0, Current = interest, Type = Interest</span>
                </td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>`;
  };

  // Assets whose Notes carry "LoanTrack:<loanId>" get an expandable detail that
  // sums loan payments by Paid By against the loan-funded component.
  const LOAN_TRACK_RE = /\bLoanTrack:([A-Za-z0-9_-]+)/i;

  const payerBadge = (who) => who === 'Dheeraj Parents'
    ? 'bg-violet-50 text-violet-700'
    : 'bg-sky-50 text-sky-700';

  const renderLoanFundedPanel = ({ loanId, loanName: fallbackName = '', loanComponent, borrower = '' }) => {
    const loan = loanId ? loanById(loanId) : null;
    const loanName = (loan && loan.name) || fallbackName || loanId || 'loan';
    const allPays = state.loanPayments || [];
    const loanPays = loanId
      ? allPays.filter(p => p.loanId === loanId)
      : (fallbackName ? allPays.filter(p => String(p.loanName || '') === String(fallbackName)) : []);
    const byPayer = new Map();
    loanPays.forEach(p => {
      const who = String(p.paidBy || 'Dheeraj').trim() || 'Dheeraj';
      if (!byPayer.has(who)) byPayer.set(who, { who, count: 0, amount: 0, principal: 0, interest: 0 });
      const g = byPayer.get(who);
      g.count += 1;
      g.amount += Number(p.amount) || 0;
      g.principal += Number(p.principal) || 0;
      g.interest += Number(p.interest) || 0;
    });
    const payers = [...byPayer.values()].sort((a, b) => b.amount - a.amount);
    const totAmt = payers.reduce((s, g) => s + g.amount, 0);
    const totPrin = payers.reduce((s, g) => s + g.principal, 0);
    const totInt = payers.reduce((s, g) => s + g.interest, 0);
    const component = Number(loanComponent) || 0;
    const prinPct = component > 0 ? Math.min(100, (totPrin / component) * 100) : 0;
    const borrowerLabel = borrower || (loan && loan.owner) || '';
    const headline = `Loan-funded component — ${formatINR(component)} via ${loanName}${borrowerLabel ? ` (${borrowerLabel})` : ''}`;
    const repaidLabel = `Principal repaid ${formatINR(totPrin)} (${prinPct.toFixed(1)}%) • ${formatINR(Math.max(0, component - totPrin))} remaining`;
    const payerRows = payers.map(g => `
      <tr class="hover:bg-slate-50 transition">
        <td class="px-2 py-1.5 whitespace-nowrap"><span class="inline-flex px-1.5 py-0.5 rounded-full text-[10px] font-medium ${payerBadge(g.who)}">${escapeHtml(g.who)}</span></td>
        <td class="px-2 py-1.5 text-right tabular-nums text-[11px] text-slate-600 whitespace-nowrap">${g.count}</td>
        <td class="px-2 py-1.5 text-right tabular-nums text-[11px] text-slate-700 whitespace-nowrap">${formatINR(g.amount)}</td>
        <td class="px-2 py-1.5 text-right tabular-nums text-[11px] text-slate-700 whitespace-nowrap">${formatINR(g.principal)}</td>
        <td class="px-2 py-1.5 text-right tabular-nums text-[11px] text-slate-600 whitespace-nowrap">${formatINR(g.interest)}</td>
      </tr>`).join('');
    return `
      <div class="rounded-lg border border-slate-200 bg-white overflow-hidden shadow-sm">
        <div class="px-2.5 py-1.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between gap-2 text-[10px] text-slate-500">
          <span class="font-semibold text-slate-700 whitespace-nowrap truncate" title="${escapeHtml(headline)}">${escapeHtml(headline)}</span>
          <span class="whitespace-nowrap" title="${escapeHtml(repaidLabel)}">${escapeHtml(repaidLabel)}</span>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-left text-[11px]">
            <thead class="bg-slate-50 text-[10px] font-semibold text-slate-500 uppercase tracking-wide border-b border-slate-200">
              <tr>
                <th class="px-2 py-1.5 whitespace-nowrap">Paid By</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Payments</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Amount Paid</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Principal</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Interest</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-100">
              ${payerRows || `<tr><td colspan="5" class="px-2 py-3 text-center text-[11px] text-slate-400">No loan payments recorded yet.</td></tr>`}
            </tbody>
            <tfoot class="bg-slate-50 border-t border-slate-200 font-semibold text-slate-800 text-[11px]">
              <tr>
                <td class="px-2 py-1.5 whitespace-nowrap">Total — ${loanPays.length} payment${loanPays.length === 1 ? '' : 's'}</td>
                <td class="px-2 py-1.5"></td>
                <td class="px-2 py-1.5 text-right tabular-nums whitespace-nowrap">${formatINR(totAmt)}</td>
                <td class="px-2 py-1.5 text-right tabular-nums whitespace-nowrap">${formatINR(totPrin)}</td>
                <td class="px-2 py-1.5 text-right tabular-nums whitespace-nowrap">${formatINR(totInt)}</td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>`;
  };

  const renderFundingBreakdownPanel = (r, spec, { loanExpandKey = '', loanExpanded = false } = {}) => {
    const dp = spec.downPayment;
    const ln = spec.loan;
    const total = (dp ? Number(dp.amount) || 0 : 0) + (ln ? Number(ln.amount) || 0 : 0);
    const loanRec = ln && ln.loanId ? loanById(ln.loanId) : null;
    const dpSource = dp ? (dp.source || 'Cash') : '';
    const lnSource = ln ? (ln.source || (loanRec && loanRec.name) || 'Loan') : '';
    const rowsHtml = [];
    if (dp) {
      rowsHtml.push(`
        <tr class="hover:bg-slate-50 transition">
          <td class="px-2 py-1.5 font-medium text-slate-900 whitespace-nowrap"><span class="inline-flex items-center gap-1"><span class="inline-block w-4"></span>Down Payment</span></td>
          <td class="px-2 py-1.5 text-right tabular-nums font-semibold text-slate-900 whitespace-nowrap">${formatINR(dp.amount)}</td>
          <td class="px-2 py-1.5 whitespace-nowrap"><span class="inline-flex px-1.5 py-0.5 rounded-full text-[10px] font-medium ${payerBadge(dp.paidBy)}">${escapeHtml(dp.paidBy || '—')}</span></td>
          <td class="px-2 py-1.5 text-slate-400 whitespace-nowrap">—</td>
          <td class="px-2 py-1.5 text-slate-600 whitespace-nowrap">${escapeHtml(dpSource)}</td>
        </tr>`);
    }
    if (ln) {
      const loanComponent = Number(ln.amount) || 0;
      const loanToggleAttrs = loanExpandKey
        ? `data-action="toggle-portfolio" data-key="${escapeHtml(loanExpandKey)}" aria-expanded="${loanExpanded}"`
        : '';
      const loanToggleTitle = `${loanExpanded ? 'Collapse' : 'Expand'} loan-funded component`;
      rowsHtml.push(`
        <tr class="hover:bg-slate-50 transition ${loanExpanded ? 'bg-indigo-50/30' : ''}">
          <td class="px-2 py-1.5 font-medium text-slate-900 whitespace-nowrap">
            <span class="inline-flex items-center gap-1">
              ${loanExpandKey ? `<button type="button" ${loanToggleAttrs} aria-label="${loanToggleTitle}" title="${loanToggleTitle}" class="inline-flex items-center justify-center w-4 h-4 rounded text-indigo-600 hover:bg-indigo-50 transition shrink-0">${invChevron(loanExpanded)}</button>` : '<span class="inline-block w-4"></span>'}
              ${loanExpandKey ? `<button type="button" ${loanToggleAttrs} class="hover:text-indigo-700 text-left">Loan Amount</button>` : 'Loan Amount'}
            </span>
          </td>
          <td class="px-2 py-1.5 text-right tabular-nums font-semibold text-slate-900 whitespace-nowrap">${formatINR(ln.amount)}</td>
          <td class="px-2 py-1.5 text-slate-400 whitespace-nowrap">—</td>
          <td class="px-2 py-1.5 whitespace-nowrap"><span class="inline-flex px-1.5 py-0.5 rounded-full text-[10px] font-medium ${payerBadge(ln.borrower)}">${escapeHtml(ln.borrower || '—')}</span></td>
          <td class="px-2 py-1.5 text-slate-600 whitespace-nowrap">${escapeHtml(lnSource)}</td>
        </tr>`);
      if (loanExpanded) {
        rowsHtml.push(`
          <tr class="bg-slate-50/60">
            <td colspan="5" class="px-2 pb-2 pt-1">
              ${renderLoanFundedPanel({
                loanId: ln.loanId,
                loanName: ln.source,
                loanComponent,
                borrower: ln.borrower
              })}
            </td>
          </tr>`);
      }
    }
    return `
      <div class="rounded-lg border border-slate-200 bg-white overflow-hidden shadow-sm">
        <div class="px-2.5 py-1.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between gap-2 text-[10px] text-slate-500">
          <span class="font-semibold text-slate-700 whitespace-nowrap truncate">${escapeHtml(r.asset || 'Asset')} — Funding Breakdown</span>
          <span class="whitespace-nowrap">Total cost ${formatINR(total)}</span>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-left text-[11px]">
            <thead class="bg-slate-50 text-[10px] font-semibold text-slate-500 uppercase tracking-wide border-b border-slate-200">
              <tr>
                <th class="px-2 py-1.5 whitespace-nowrap">Component</th>
                <th class="px-2 py-1.5 text-right whitespace-nowrap">Amount</th>
                <th class="px-2 py-1.5 whitespace-nowrap">Paid By</th>
                <th class="px-2 py-1.5 whitespace-nowrap">In the Name Of</th>
                <th class="px-2 py-1.5 whitespace-nowrap">Source</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-100">${rowsHtml.join('')}</tbody>
            <tfoot class="bg-slate-50 border-t border-slate-200 font-semibold text-slate-800 text-[11px]">
              <tr>
                <td class="px-2 py-1.5 whitespace-nowrap">Total</td>
                <td class="px-2 py-1.5 text-right tabular-nums whitespace-nowrap">${formatINR(total)}</td>
                <td class="px-2 py-1.5" colspan="3"></td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>`;
  };

  const renderLoanAssetRow = (r, loanId, { indent = 0 } = {}) => {
    const phase = investmentPhase(r);
    const expandKey = `loanasset::${r.id}`;
    const expanded = state.expandedPortfolios.has(expandKey);
    const gain = Number(r.current || 0) - Number(r.invested || 0);
    const pct = Number(r.invested) > 0 ? (gain / Number(r.invested)) * 100 : 0;
    const loanComponent = Number(r.invested) || 0;

    let html = `
      <tr class="hover:bg-slate-50 transition ${expanded ? 'bg-indigo-50/30' : ''}">
        ${invDateCell(r.date)}
        ${invAssetCell({ title: r.asset, expandKey, expanded, expandLabel: 'loan repayment detail', subtitleHtml: `${invPhaseBadge(phase)}${invSubText(r.platform)}`, indent })}
        ${invOwnerCell(r.owner)}
        ${invCategoryCell(r.category)}
        ${invTypeCell(r.type)}
        ${invAmountCell(r.invested)}
        ${invAmountCell(r.current, true)}
        ${invGainCell(gain, pct)}
        ${invUpdatedCell(r)}
        ${invActionsCell(r.id)}
      </tr>`;

    if (!expanded) return html;

    html += `
      <tr class="bg-slate-50/70">
        <td colspan="10" class="px-2 pb-3 pt-1" style="padding-left:${8 + indent * 16}px">
          ${renderLoanFundedPanel({ loanId, loanComponent })}
        </td>
      </tr>`;
    return html;
  };

  // Assets carrying "FundSpec:..." notes render as a single expandable ledger row
  // showing the full asset value; expansion breaks it into Down Payment + Loan.
  const renderFundRow = (entry, { indent = 0 } = {}) => {
    const r = entry.row;
    const spec = entry.spec;
    const expandKey = `fundasset::${r.id}`;
    const expanded = state.expandedPortfolios.has(expandKey);
    const total = (spec.downPayment ? Number(spec.downPayment.amount) || 0 : 0) +
      (spec.loan ? Number(spec.loan.amount) || 0 : 0);
    const invested = Number(r.invested) || total;
    const current = Number(r.current) || invested;
    const gain = current - invested;
    const pct = invested > 0 ? (gain / invested) * 100 : 0;
    const title = r.asset || 'Asset';
    const paidBy = spec.downPayment && spec.downPayment.paidBy;
    const subline = invSubText(paidBy ? `Paid by ${paidBy}` : 'Funding breakdown');

    let html = `
      <tr class="hover:bg-slate-50 transition ${expanded ? 'bg-indigo-50/30' : ''}">
        ${invDateCell(r.date)}
        ${invAssetCell({ title, expandKey, expanded, expandLabel: 'funding breakdown', subtitleHtml: subline, indent })}
        ${invOwnerCell(r.owner)}
        ${invCategoryCell(r.category)}
        ${invTypeCell(r.type)}
        ${invAmountCell(invested)}
        ${invAmountCell(current, true)}
        ${invGainCell(gain, pct)}
        ${invUpdatedCell(r)}
        ${invActionsCell(r.id)}
      </tr>`;

    if (!expanded) return html;

    const nestedLoanKey = `fundasset::${r.id}::loan`;
    const panel = renderFundingBreakdownPanel(r, spec, {
      loanExpandKey: nestedLoanKey,
      loanExpanded: state.expandedPortfolios.has(nestedLoanKey)
    });
    html += `
      <tr class="bg-slate-50/70">
        <td colspan="10" class="px-2 pb-3 pt-1" style="padding-left:${8 + indent * 16}px">${panel}</td>
      </tr>`;
    return html;
  };

  const aggregateAssetRows = (rows) => {
    const invested = sumInvested(rows);
    const current = sumCurrent(rows);
    const gain = current - invested;
    const pct = invested > 0 ? (gain / invested) * 100 : 0;
    const owners = [...new Set(rows.map(r => r.owner).filter(Boolean))];
    const ownerText = owners.length <= 1 ? (owners[0] || '—') : `${owners.length} owners`;
    const dates = [...new Set(rows.map(r => r.date).filter(Boolean))].sort();
    const latestDate = dates.length ? dates[dates.length - 1] : '';
    const latest = rows.reduce((best, r) => {
      const t = Date.parse(r.updatedAt || '') || 0;
      const bt = Date.parse((best && best.updatedAt) || '') || 0;
      return (!best || t > bt) ? r : best;
    }, null);
    return { invested, current, gain, pct, ownerText, latestDate, latest };
  };

  const renderAssetGroupRow = ({ kind, phase, category = '', rows, title, key, expanded, indent = 0, subtitle, expandLabel, rowTypeLabel, ownerLabel, addOwner = '' }) => {
    const agg = aggregateAssetRows(rows);
    const phaseTint = kind === 'phase'
      ? (phase === 'Pre-Marriage' ? 'bg-amber-50/30' : phase === 'Real Estate' ? 'bg-teal-50/30' : 'bg-sky-50/30')
      : '';
    const expandedTint = kind === 'phase'
      ? (phase === 'Pre-Marriage' ? 'bg-amber-50/60' : phase === 'Real Estate' ? 'bg-teal-50/60' : 'bg-sky-50/60')
      : (kind === 'owner' ? 'bg-slate-100/70' : 'bg-indigo-50/30');
    const rowClass = expanded ? expandedTint : phaseTint;
    const categoryCell = kind === 'phase' ? 'All' : category;
    const typeLabel = rowTypeLabel || (kind === 'phase' ? (phase === 'Real Estate' ? 'Asset Class' : 'Phase') : 'Category');
    // Pre/Post-Marriage groups mix Dheeraj & Lasya holdings, so a single owner
    // label would mislead — leave it blank. Real Estate rows keep the owner;
    // owner nodes show their own name.
    const ownerDisplay = ownerLabel !== undefined ? ownerLabel : (phase === 'Real Estate' ? agg.ownerText : '—');
    const resolvedExpandLabel = expandLabel || (kind === 'phase' ? `${phase} assets` : `${assetCategoryLabel(category)} holdings`);
    return `
      <tr class="hover:bg-slate-50/80 transition ${rowClass}">
        ${invDateCell(agg.latestDate)}
        ${invAssetCell({
          title,
          expandKey: key,
          expanded,
          expandLabel: resolvedExpandLabel,
          subtitleHtml: invSubText(subtitle),
          indent
        })}
        ${invOwnerCell(ownerDisplay)}
        ${invCategoryCell(categoryCell)}
        ${invTypeCell(typeLabel)}
        ${invAmountCell(agg.invested)}
        ${invAmountCell(agg.current, true)}
        ${invGainCell(agg.gain, agg.pct)}
        ${invUpdatedCell(agg.latest || {})}
        <td class="px-2 py-2 text-right whitespace-nowrap">${invAddButton(phase, kind === 'category' || kind === 'owner' ? category : '', addOwner)}</td>
      </tr>`;
  };

  const requiredOrder = new Map(REQUIRED_ASSET_CATEGORIES.map((cat, i) => [cat, i]));
  const corpusOrder = new Map((state.lists.corpusCategories || []).map((cat, i) => [cat, i]));
  const categoryRank = (category) => {
    if (requiredOrder.has(category)) return requiredOrder.get(category);
    if (corpusOrder.has(category)) return 100 + corpusOrder.get(category);
    return 10000;
  };
  const sortCategories = (cats) => [...new Set(cats)].sort((a, b) =>
    categoryRank(a) - categoryRank(b) || String(a).localeCompare(String(b))
  );

  const renderHoldingRows = (rows, indent) => rows.map(r => {
    const spec = parseFundSpec(r.notes);
    if (spec && (spec.downPayment || spec.loan)) return renderFundRow({ row: r, spec }, { indent });
    const lt = LOAN_TRACK_RE.exec(String(r.notes || ''));
    if (lt) return renderLoanAssetRow(r, lt[1], { indent });
    return renderStandardRow(r, { indent });
  }).join('');

  // Post-Marriage categories always expose Dheeraj & Lasya owner nodes; any
  // additional owners found in the rows are appended in alphabetical order.
  const ownerNodesFor = (rows) => {
    const present = new Set(rows.map(rowOwnerName));
    const list = [...ASSET_OWNER_ORDER];
    [...present].filter(o => !ASSET_OWNER_ORDER.includes(o)).sort().forEach(o => list.push(o));
    return list;
  };

  const bodyHtml = [];
  const phasesToRender = fPhase ? [fPhase] : ASSET_PHASES;
  for (const phase of phasesToRender) {
    const phaseRows = filtered.filter(r => investmentPhase(r) === phase);
    const isRealEstateBucket = phase === 'Real Estate';
    let cats = [];
    if (!isRealEstateBucket) {
      if (fCat) cats = [fCat];
      else {
        const present = [...new Set(phaseRows.map(r => r.category).filter(Boolean))];
        cats = (q || fOwner || fMonth) ? present : [...new Set([...REQUIRED_ASSET_CATEGORIES, ...present])];
      }
      cats = sortCategories(cats);
    }

    const phaseKey = phaseExpandKey(phase);
    const phaseExpanded = state.expandedPortfolios.has(phaseKey);
    const phaseHoldings = displayHoldingCount(phaseRows);
    const subtitle = isRealEstateBucket
      ? `${phaseRows.length} asset${phaseRows.length === 1 ? '' : 's'}`
      : `${phaseHoldings} holding${phaseHoldings === 1 ? '' : 's'} • ${cats.length} categor${cats.length === 1 ? 'y' : 'ies'}`;
    bodyHtml.push(renderAssetGroupRow({
      kind: 'phase',
      phase,
      rows: phaseRows,
      title: phase,
      key: phaseKey,
      expanded: phaseExpanded,
      indent: 0,
      subtitle
    }));

    if (!phaseExpanded) continue;
    if (isRealEstateBucket) {
      if (!phaseRows.length) {
        bodyHtml.push(`<tr><td colspan="10" class="px-4 py-3 text-center text-[11px] text-slate-400">No Real Estate assets yet — use + Add above to create one.</td></tr>`);
      } else {
        bodyHtml.push(renderHoldingRows(phaseRows, 1));
      }
      continue;
    }
    if (!cats.length) {
      bodyHtml.push(`<tr><td colspan="10" class="px-4 py-4 text-center text-[11px] text-slate-400">No categories match your filters.</td></tr>`);
      continue;
    }

    for (const category of cats) {
      const catRows = phaseRows.filter(r => r.category === category);
      const catKey = categoryExpandKey(phase, category);
      const catExpanded = state.expandedPortfolios.has(catKey);
      bodyHtml.push(renderAssetGroupRow({
        kind: 'category',
        phase,
        category,
        rows: catRows,
        title: assetCategoryLabel(category),
        key: catKey,
        expanded: catExpanded,
        indent: 1,
        subtitle: catRows.length
          ? (TXN_LEDGER_CATEGORIES.has(category)
            ? `1 account • ${catRows.length} transaction${catRows.length === 1 ? '' : 's'}`
            : `${catRows.length} holding${catRows.length === 1 ? '' : 's'}`)
          : (TXN_LEDGER_CATEGORIES.has(category) ? 'No transactions yet' : 'No holdings yet')
      }));

      if (!catExpanded) continue;
      if (phase === 'Post-Marriage') {
        // Post-Marriage splits every category into Dheeraj / Lasya owner nodes;
        // expanding an owner reveals just that owner's holdings or transactions.
        for (const owner of ownerNodesFor(catRows)) {
          const ownerRows = catRows.filter(r => rowOwnerName(r) === owner);
          const oKey = ownerExpandKey(phase, category, owner);
          const oExpanded = state.expandedPortfolios.has(oKey);
          const oCount = ownerRows.length;
          const oSubtitle = TXN_LEDGER_CATEGORIES.has(category)
            ? (oCount ? `1 account • ${oCount} transaction${oCount === 1 ? '' : 's'}` : 'No transactions')
            : (oCount ? `${oCount} holding${oCount === 1 ? '' : 's'}` : 'No holdings');
          bodyHtml.push(renderAssetGroupRow({
            kind: 'owner',
            phase,
            category,
            rows: ownerRows,
            title: owner,
            key: oKey,
            expanded: oExpanded,
            indent: 2,
            subtitle: oSubtitle,
            expandLabel: `${owner} — ${assetCategoryLabel(category)}`,
            rowTypeLabel: 'Owner',
            ownerLabel: owner,
            addOwner: owner === 'Unassigned' ? '' : owner
          }));
          if (!oExpanded) continue;
          if (isPortfolioRow({ category })) {
            bodyHtml.push(`
              <tr class="bg-slate-50/70">
                <td colspan="10" class="px-2 pb-3 pt-1" style="padding-left:40px">${renderPortfolioDetailPanel(ownerRows, category, phase)}</td>
              </tr>`);
          } else if (TXN_LEDGER_CATEGORIES.has(category)) {
            bodyHtml.push(`
              <tr class="bg-slate-50/70">
                <td colspan="10" class="px-2 pb-3 pt-1" style="padding-left:40px">${renderTxnLedgerPanel(ownerRows, phase, category, owner)}</td>
              </tr>`);
          } else if (!ownerRows.length) {
            bodyHtml.push(`<tr><td colspan="10" class="px-4 py-3 text-center text-[11px] text-slate-400" style="padding-left:56px">No ${escapeHtml(assetCategoryLabel(category))} holdings for ${escapeHtml(owner)} yet.</td></tr>`);
          } else {
            bodyHtml.push(renderHoldingRows(ownerRows, 3));
          }
        }
        continue;
      }
      if (isPortfolioRow({ category })) {
        bodyHtml.push(`
          <tr class="bg-slate-50/70">
            <td colspan="10" class="px-2 pb-3 pt-1" style="padding-left:24px">${renderPortfolioDetailPanel(catRows, category, phase)}</td>
          </tr>`);
      } else if (TXN_LEDGER_CATEGORIES.has(category)) {
        bodyHtml.push(`
          <tr class="bg-slate-50/70">
            <td colspan="10" class="px-2 pb-3 pt-1" style="padding-left:24px">${renderTxnLedgerPanel(catRows, phase, category)}</td>
          </tr>`);
      } else if (!catRows.length) {
        bodyHtml.push(`<tr><td colspan="10" class="px-4 py-3 text-center text-[11px] text-slate-400">No ${escapeHtml(assetCategoryLabel(category))} holdings yet — use + Add above to create one.</td></tr>`);
      } else {
        bodyHtml.push(renderHoldingRows(catRows, 2));
      }
    }
  }

  $('investment-table-body').innerHTML = bodyHtml.length
    ? bodyHtml.join('')
    : `<tr><td colspan="10" class="px-4 py-8 text-center text-xs text-slate-400">${all.length ? 'No assets match your filters.' : 'No assets yet — add your first holding using the form above.'}</td></tr>`;
}

// ---------- WEALTH 2050 PROJECTION ---------------------------------------------
// Every asset class and every logged month is its own wealthProjection workbook
// row (see parseProjEntry in utils.js):
//   ProjAsset:key~label~currentValue~returnPct
//   ProjMonth:YYYY-MM~income~expense|assetKey~invested|...
// The projection compounds each asset's current value (from today) and every
// logged monthly amount at its expected return through Dec 2050.
const PROJ_END_KEY = '2050-12'; // December 2050
const PROJ_END_LABEL = 'Dec 2050';

// Asset classes are derived from Assets & Investments holdings (Post-Marriage
// + Real Estate), same mapping the old calculator used.
const PROJ_ASSETS = [
  { key: 'mf',     label: 'Mutual Funds',       ret: 12 },
  { key: 'equity', label: 'Stocks / Equity',    ret: 12 },
  { key: 'fd',     label: 'Fixed Deposits',     ret: 7 },
  { key: 'ppf',    label: 'PPF',                ret: 7.1 },
  { key: 'rd',     label: 'Recurring Deposits', ret: 7 },
  { key: 'gold',   label: 'Gold',               ret: 9 },
  { key: 'epf',    label: 'EPF',                ret: 8.15 },
  { key: 'other',  label: 'Other',              ret: 8 },
];

const projCategoryKey = (category, phase) => {
  const c = String(category || '').toLowerCase();
  if (phase === 'Real Estate' || c.includes('real estate')) return 'other';
  if (c.includes('mutual')) return 'mf';
  if (c.includes('equities') || c.includes('stock')) return 'equity';
  if (c === 'ppf') return 'ppf';
  if (c === 'epf') return 'epf';
  if (c.includes('gold') || c.includes('commod')) return 'gold';
  if (c.includes('recurring') || /\brd\b/.test(c)) return 'rd';
  if (c.includes('fixed') || /\bfd\b/.test(c) || c.includes('deposit')) return 'fd';
  return 'other';
};

function projectionPrefillValues() {
  const totals = new Map(PROJ_ASSETS.map(a => [a.key, 0]));
  state.investments.forEach(r => {
    const phase = investmentPhase(r);
    if (phase !== 'Post-Marriage' && phase !== 'Real Estate') return;
    const key = projCategoryKey(r.category, phase);
    totals.set(key, (totals.get(key) || 0) + (Number(r.current) || 0));
  });
  return totals;
}

// Derived asset rows: fixed classes with live current values from holdings.
function projDerivedAssets() {
  const totals = projectionPrefillValues();
  return PROJ_ASSETS.map(a => ({
    key: a.key, label: a.label, ret: a.ret,
    value: Math.round(totals.get(a.key) || 0)
  }));
}

// Whole months between two YYYY-MM keys (b - a).
function projMonthDiff(a, b) {
  const pa = /^(\d{4})-(\d{2})$/.exec(String(a || ''));
  const pb = /^(\d{4})-(\d{2})$/.exec(String(b || ''));
  if (!pa || !pb) return 0;
  return (Number(pb[1]) - Number(pa[1])) * 12 + (Number(pb[2]) - Number(pa[2]));
}

function projEntries(kind) {
  return (state.wealthProjection || [])
    .map(entry => ({ entry, cfg: parseProjEntry(entry && entry.config) }))
    .filter(x => x.cfg && x.cfg.kind === kind);
}
const projMonthRows = () =>
  projEntries('month').sort((a, b) => String(a.cfg.month).localeCompare(String(b.cfg.month)));

function projInvestedTotal(cfg) {
  const inv = cfg && cfg.invested && typeof cfg.invested === 'object' ? cfg.invested : {};
  return Object.keys(inv).reduce((s, k) => s + (Number(inv[k]) || 0), 0);
}

// Months whose edit panel is expanded (keyed by YYYY-MM).
function projOpenMonths() {
  if (!state.projOpenMonths) state.projOpenMonths = new Set();
  return state.projOpenMonths;
}

// Asset-class row: label + live value are read-only (derived from holdings);
// only the expected return is editable (page-local, feeds the projection).
function projAssetRowHtml(a) {
  const inp = 'w-20 text-right rounded-lg border border-slate-300 px-2 py-1.5 text-xs tabular-nums outline-none focus:ring-2 focus:ring-indigo-500';
  return `
    <tr data-key="${escapeHtml(a.key)}">
      <td class="px-4 py-2.5 font-medium text-slate-800 whitespace-nowrap">${escapeHtml(a.label)}</td>
      <td class="px-4 py-2.5 text-right tabular-nums text-xs text-slate-700">${a.value ? formatINR(a.value) : '—'}</td>
      <td class="px-4 py-2.5 text-right"><input type="number" step="0.1" min="0" data-aret="${escapeHtml(a.key)}" value="${a.ret}" class="${inp}" /></td>
      <td class="px-4 py-2.5 text-right tabular-nums text-xs font-semibold text-slate-900 proj-fv">₹0</td>
      <td class="px-4 py-2.5 text-right tabular-nums text-xs proj-gain">₹0</td>
    </tr>`;
}

function addProjMonth() {
  const input = $('proj-month-input');
  const month = String((input && input.value) || '').trim();
  if (!/^\d{4}-\d{2}$/.test(month)) { showToast('Pick a month first.', 'warning'); return; }
  const existing = projMonthRows().find(r => r.cfg.month === month);
  if (existing) {
    projOpenMonths().add(month);
    renderProjectionTab();
    showToast(`${formatMonthLabel(month)} is already logged — opened for editing.`, 'warning');
    return;
  }
  const res = commitOp(createOp('add', {
    ledger: 'wealthProjection',
    entry: { name: formatMonthLabel(month), config: formatProjMonth({ month, income: 0, expense: 0, invested: {} }), notes: '' }
  }), `Month ${formatMonthLabel(month)} added`);
  if (res && res.applied) {
    projOpenMonths().add(month);
    renderProjectionTab();
  }
}

// Reads the expanded edit panel for `monthKey` and commits the month record.
function saveProjMonth(monthKey, panel) {
  if (!panel) return;
  const field = (f) => { const el = panel.querySelector(`input[data-mfield="${f}"]`); return el ? el.value : ''; };
  const income = Math.max(0, Number(field('income')) || 0);
  const expense = Math.max(0, Number(field('expense')) || 0);
  const invested = {};
  panel.querySelectorAll('input[data-mfield="invested"]').forEach(inp => {
    invested[inp.dataset.akey] = Math.max(0, Number(inp.value) || 0);
  });
  const existing = projMonthRows().find(r => r.cfg.month === monthKey);
  const entry = {
    name: formatMonthLabel(monthKey),
    config: formatProjMonth({ month: monthKey, income, expense, invested }),
    notes: existing ? (existing.entry.notes || '') : ''
  };
  const opPayload = existing
    ? { ledger: 'wealthProjection', targetId: existing.entry.id, entry }
    : { ledger: 'wealthProjection', entry };
  const res = commitOp(createOp(existing ? 'update' : 'add', opPayload), `${formatMonthLabel(monthKey)} saved`);
  if (res && res.applied) projOpenMonths().delete(monthKey);
}

function cancelProjMonth(monthKey) {
  projOpenMonths().delete(monthKey);
  renderProjLedger();
}

// Expanded edit panel for one month record — income, expenses and a monthly
// invested input per asset class.
function projMonthPanelHtml({ entry, cfg }, assets) {
  const num = (v) => (Number(v) ? Number(v) : '');
  const inp = 'w-full rounded-lg border border-slate-300 px-2 py-1.5 text-xs tabular-nums outline-none focus:ring-2 focus:ring-indigo-500';
  const fy = fyForDate(cfg.month);
  return `
    <tr class="proj-m proj-month-panel" data-fy="${escapeHtml(fy)}" data-month="${escapeHtml(cfg.month)}"><td colspan="5" class="px-4 py-3 bg-slate-50/70">
      <div class="grid grid-cols-1 sm:grid-cols-3 gap-3">
        <label class="block">
          <span class="block text-[11px] font-semibold text-slate-500 uppercase tracking-wide mb-1">Income (₹)</span>
          <input type="number" min="0" step="1000" data-mfield="income" value="${num(cfg.income)}" class="${inp}" />
        </label>
        <label class="block">
          <span class="block text-[11px] font-semibold text-slate-500 uppercase tracking-wide mb-1">Expenses (₹)</span>
          <input type="number" min="0" step="1000" data-mfield="expense" value="${num(cfg.expense)}" class="${inp}" />
        </label>
        <div class="flex items-end">
          <p class="text-[11px] text-slate-500 leading-relaxed">Invested amounts are logged per asset class — they don't have to match income − expenses (you can hold cash in bank or invest later).</p>
        </div>
      </div>
      <div class="mt-3">
        <p class="text-[11px] font-semibold text-slate-500 uppercase tracking-wide">Invested per asset class (₹)</p>
        <div class="mt-1.5 grid grid-cols-2 sm:grid-cols-4 gap-2">
          ${assets.map(a => `
            <label class="block">
              <span class="block text-[11px] text-slate-500 mb-0.5 truncate">${escapeHtml(a.label || a.key)}</span>
              <input type="number" min="0" step="500" data-mfield="invested" data-akey="${escapeHtml(a.key)}" value="${num(cfg.invested ? cfg.invested[a.key] : 0)}" class="${inp}" />
            </label>`).join('')}
        </div>
      </div>
      <div class="mt-3 flex items-center gap-2">
        <button type="button" data-action="proj-month-save" data-month="${escapeHtml(cfg.month)}" class="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg text-xs font-semibold bg-indigo-600 text-white hover:bg-indigo-700 transition">Save month</button>
        <button type="button" data-action="proj-month-cancel" data-month="${escapeHtml(cfg.month)}" class="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:bg-slate-100 border border-slate-200 transition">Cancel</button>
        <button type="button" data-action="delete" data-type="wealthProjection" data-id="${escapeHtml(entry.id)}" class="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg text-xs font-semibold text-rose-600 hover:bg-rose-50 border border-rose-200 transition ml-auto">Delete month</button>
      </div>
    </td></tr>`;
}

// Renders the FY-grouped monthly savings log (saved records only).
function renderProjLedger() {
  const body = $('proj-ledger-body');
  if (!body) return;
  const rows = projMonthRows();
  if (!rows.length) {
    body.innerHTML = `<tr><td colspan="5" class="px-4 py-8 text-center text-xs text-slate-400">No months logged yet — pick a month above and press <strong>Add month</strong>.</td></tr>`;
    return;
  }
  const assets = projDerivedAssets();
  const open = projOpenMonths();
  const groups = [];
  rows.forEach(r => {
    const fy = fyForDate(r.cfg.month);
    const last = groups[groups.length - 1];
    if (last && last.fy === fy) last.rows.push(r);
    else groups.push({ fy, rows: [r] });
  });
  let cum = 0;
  body.innerHTML = groups.map(g => {
    let gInv = 0; let gInc = 0; let gExp = 0;
    const monthHtml = g.rows.map(({ entry, cfg }) => {
      const inv = projInvestedTotal(cfg);
      cum += inv; gInv += inv; gInc += cfg.income; gExp += cfg.expense;
      const isOpen = open.has(cfg.month);
      return `
        <tr class="proj-m proj-month-row cursor-pointer hover:bg-slate-50 transition" data-fy="${escapeHtml(g.fy)}" data-month="${escapeHtml(cfg.month)}">
          <td class="px-4 py-2">
            <span class="inline-flex items-center gap-1.5 text-xs font-medium text-slate-700 whitespace-nowrap">
              <svg class="w-2.5 h-2.5 ${isOpen ? 'rotate-90' : ''} text-slate-300 transition-transform" fill="none" stroke="currentColor" stroke-width="2.5" viewBox="0 0 24 24" aria-hidden="true"><path stroke-linecap="round" stroke-linejoin="round" d="M9 5l7 7-7 7" /></svg>
              ${escapeHtml(formatMonthLabel(cfg.month))}
            </span>
          </td>
          <td class="px-4 py-2 text-right tabular-nums text-xs text-slate-600">${cfg.income ? formatINR(cfg.income) : '—'}</td>
          <td class="px-4 py-2 text-right tabular-nums text-xs text-slate-600">${cfg.expense ? formatINR(cfg.expense) : '—'}</td>
          <td class="px-4 py-2 text-right tabular-nums text-xs font-medium text-slate-800">${inv ? formatINR(inv) : '—'}</td>
          <td class="px-4 py-2 text-right tabular-nums text-xs text-slate-500">${formatINR(cum)}</td>
        </tr>
        ${isOpen ? projMonthPanelHtml({ entry, cfg }, assets) : ''}`;
    }).join('');
    return `
      <tr class="proj-fy bg-slate-50/80 cursor-pointer hover:bg-slate-100/70 transition" data-fy="${escapeHtml(g.fy)}">
        <td colspan="5" class="px-4 py-2">
          <span class="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-700">
            <svg class="w-2.5 h-2.5 rotate-90 text-slate-300 transition-transform" fill="none" stroke="currentColor" stroke-width="2.5" viewBox="0 0 24 24" aria-hidden="true"><path stroke-linecap="round" stroke-linejoin="round" d="M9 5l7 7-7 7" /></svg>
            ${escapeHtml(formatFY(g.fy))}
            <span class="pl-fy-meta ml-2 text-[11px] font-normal text-slate-400">• ${g.rows.length} mo • invested ${formatINR(gInv)} • net ${formatINR(gInc - gExp)}</span>
          </span>
        </td>
      </tr>
      ${monthHtml}`;
  }).join('');
}

function recalcProjection() {
  const tbody = $('proj-asset-body');
  // Asset classes derive from holdings; the return % comes from the row input
  // (falls back to the class default when the input isn't rendered yet).
  const assets = projDerivedAssets().map(a => {
    const retEl = tbody && tbody.querySelector(`input[data-aret="${a.key}"]`);
    const typed = retEl ? Number(retEl.value) : NaN;
    return { ...a, ret: Number.isFinite(typed) ? typed : a.ret };
  });
  const monthRows = projMonthRows();
  const nowKey = localMonthStr();
  const setText = (id, v) => { const el = $(id); if (el) el.textContent = v; };

  // Corpus at Dec 2050 per asset: the current value compounds from today; each
  // logged month's invested amount compounds from its own month to Dec 2050.
  const valPeriods = Math.max(0, projMonthDiff(nowKey, PROJ_END_KEY));
  const calcs = assets.map(a => {
    const i = (Number(a.ret) || 0) / 100 / 12;
    const grow = (n) => Math.pow(1 + i, Math.max(0, n));
    let fv = (Number(a.value) || 0) * grow(valPeriods);
    let invested = Number(a.value) || 0;
    monthRows.forEach(({ cfg: mc }) => {
      const amt = Number(mc.invested && mc.invested[a.key]) || 0;
      if (amt > 0) {
        invested += amt;
        fv += amt * grow(projMonthDiff(mc.month, PROJ_END_KEY));
      }
    });
    return { ...a, fv, gain: fv - invested };
  });
  const corpus = calcs.reduce((s, c) => s + c.fv, 0);
  const totalV = assets.reduce((s, a) => s + (Number(a.value) || 0), 0);
  const totalLogged = monthRows.reduce((s, r) => s + projInvestedTotal(r.cfg), 0);
  const totalInvested = totalV + totalLogged;
  const totalGain = corpus - totalInvested;

  if (tbody) {
    calcs.forEach(c => {
      const tr = tbody.querySelector(`tr[data-key="${CSS.escape(c.key)}"]`);
      if (!tr) return;
      const fEl = tr.querySelector('.proj-fv');
      const gEl = tr.querySelector('.proj-gain');
      if (fEl) fEl.textContent = formatINR(c.fv);
      if (gEl) {
        gEl.textContent = `${c.gain >= 0 ? '+' : '-'}${formatINR(Math.abs(c.gain))}`;
        gEl.className = `px-4 py-2.5 text-right tabular-nums text-xs proj-gain ${c.gain >= 0 ? 'text-emerald-600' : 'text-rose-600'}`;
      }
    });
  }
  setText('proj-total-current', formatINR(totalV));
  setText('proj-total-2050', formatINR(corpus));
  setText('proj-total-gain', `${totalGain >= 0 ? '+' : '-'}${formatINR(Math.abs(totalGain))}`);

  const kpi = (label, value, sub, colorClass) => `
    <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm">
      <p class="text-xs font-medium text-slate-500 uppercase tracking-wide">${label}</p>
      <p class="mt-2 text-xl font-bold ${colorClass} tabular-nums">${value}</p>
      <p class="mt-1 text-xs text-slate-500">${sub}</p>
    </div>`;
  const kpiHost = $('proj-kpi-cards');
  const monthSpan = monthRows.length
    ? `${formatMonthLabel(monthRows[0].cfg.month)} → ${formatMonthLabel(monthRows[monthRows.length - 1].cfg.month)}`
    : 'No months logged yet';
  if (kpiHost) {
    kpiHost.innerHTML =
      kpi(`Projected Corpus @ ${PROJ_END_LABEL}`, formatINR(corpus), `${monthRows.length} logged month${monthRows.length === 1 ? '' : 's'} compounding monthly to Dec 2050`, 'text-indigo-700') +
      kpi('Total Invested', formatINR(totalInvested), `Current ${formatINR(totalV)} + ${formatINR(totalLogged)} logged`, 'text-slate-900') +
      kpi('Est. Investment Gains', `${totalGain >= 0 ? '+' : '-'}${formatINR(Math.abs(totalGain))}`, `${monthRows.length} months • monthly compounding`, totalGain >= 0 ? 'text-emerald-600' : 'text-rose-600') +
      kpi('Logged Period', String(monthRows.length), monthSpan, 'text-sky-600');
  }

  // Chart — only instantiate while the tab is visible (0×0 canvas otherwise).
  if (state.charts.proj) { state.charts.proj.destroy(); delete state.charts.proj; }
  const canvas = $('chart-projection');
  const visible = $('tab-projection') && !$('tab-projection').classList.contains('hidden');
  if (!canvas || !visible || typeof globalThis.Chart === 'undefined') return;

  // Snapshots: every logged month plus each December from the earliest logged
  // (or current) year through Dec 2050.
  const snapSet = new Set(monthRows.map(r => r.cfg.month).filter(m => projMonthDiff(m, PROJ_END_KEY) >= 0));
  const firstYear = Math.min(
    Number(nowKey.slice(0, 4)),
    monthRows.length ? Number(monthRows[0].cfg.month.slice(0, 4)) : Number(nowKey.slice(0, 4))
  );
  for (let y = firstYear; y <= 2050; y++) snapSet.add(`${y}-12`);
  snapSet.add(nowKey);
  snapSet.add(PROJ_END_KEY);
  const snaps = [...snapSet].sort();

  const growAsset = (a, n) => {
    const i = (Number(a.ret) || 0) / 100 / 12;
    return Math.pow(1 + i, Math.max(0, n));
  };
  const corpusAt = (s) => Math.round(assets.reduce((sum, a) => {
    const v0 = Number(a.value) || 0;
    let v = s >= nowKey ? v0 * growAsset(a, projMonthDiff(nowKey, s)) : v0;
    monthRows.forEach(({ cfg: mc }) => {
      if (mc.month > s) return;
      const amt = Number(mc.invested && mc.invested[a.key]) || 0;
      if (amt > 0) v += amt * growAsset(a, projMonthDiff(mc.month, s));
    });
    return sum + v;
  }, 0));
  const investedAt = (s) => Math.round(totalV + monthRows.reduce((sum, r) =>
    (r.cfg.month <= s ? sum + projInvestedTotal(r.cfg) : sum), 0));

  const labels = snaps.map(formatMonthLabel);
  const corpusLine = snaps.map(corpusAt);
  const investedLine = snaps.map(investedAt);
  state.charts.proj = new globalThis.Chart(canvas, {
    type: 'line',
    data: {
      labels,
      datasets: [
        { label: `Projected corpus @ ${PROJ_END_LABEL}`, data: corpusLine, borderColor: '#4f46e5', backgroundColor: 'rgba(79,70,229,0.08)', fill: true, tension: 0.3, pointRadius: 0, borderWidth: 2 },
        { label: 'Amount invested', data: investedLine, borderColor: '#94a3b8', borderDash: [5, 4], fill: false, tension: 0, pointRadius: 0, borderWidth: 1.5 }
      ]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      interaction: { mode: 'index', intersect: false },
      plugins: {
        legend: { position: 'bottom', labels: { boxWidth: 10, font: { size: 11 } } },
        tooltip: {
          callbacks: {
            title: items => (items[0] ? items[0].label : ''),
            label: item => ` ${item.dataset.label}: ${formatINR(item.parsed.y)}`
          }
        }
      },
      scales: {
        y: { beginAtZero: true, grid: { color: chartGridColor() }, ticks: { callback: v => (v >= 1e7 ? `₹${(v / 1e7).toFixed(1)}Cr` : v >= 1e5 ? `₹${(v / 1e5).toFixed(1)}L` : `₹${Math.round(v / 1000)}K`) } },
        x: { grid: { display: false }, ticks: { maxTicksLimit: 13 } }
      }
    }
  });
}

function renderProjectionTab() {
  const section = $('tab-projection');
  if (!section) return;
  const tbody = $('proj-asset-body');
  if (!tbody) return;

  // One-time wiring: return-% edits recalc live; ledger clicks expand months
  // and collapse FY groups.
  if (!tbody.dataset.built) {
    tbody.dataset.built = '1';
    tbody.addEventListener('input', (e) => {
      if (e.target && e.target.dataset && e.target.dataset.aret) recalcProjection();
    });
  }
  const ledgerBody = $('proj-ledger-body');
  if (ledgerBody && !ledgerBody.dataset.built) {
    ledgerBody.dataset.built = '1';
    ledgerBody.addEventListener('click', (e) => {
      const monthRow = e.target.closest('.proj-month-row');
      if (monthRow && !e.target.closest('button')) {
        const m = monthRow.dataset.month;
        const s = projOpenMonths();
        if (s.has(m)) s.delete(m); else s.add(m);
        renderProjLedger();
        return;
      }
      const fyRow = e.target.closest('tr.proj-fy');
      if (!fyRow) return;
      const fy = fyRow.dataset.fy;
      const rows = ledgerBody.querySelectorAll(`tr.proj-m[data-fy="${fy}"]`);
      const expanded = rows.length > 0 && !rows[0].classList.contains('hidden');
      rows.forEach(r => r.classList.toggle('hidden', expanded));
      const svg = fyRow.querySelector('svg');
      if (svg) svg.classList.toggle('rotate-90', !expanded);
    });
  }

  // Rebuild asset rows when the derived values change (holdings updates).
  const assets = projDerivedAssets();
  const asig = assets.map(a => `${a.key}:${a.value}:${a.label}`).join(';');
  if (tbody.dataset.asig !== asig) {
    tbody.dataset.asig = asig;
    tbody.innerHTML = assets.map(projAssetRowHtml).join('');
  }
  renderProjLedger();
  recalcProjection();
}

// ---------- TAB 6: LOANS & PAYMENTS ----------------------------------------------------
function loanById(id) { return state.loans.find(l => l.id === id) || null; }
function liabilityById(id) { return state.liabilities.find(l => l.id === id) || null; }
function loanTotals(loan) { return computeLoanTotals(loan, state.loanPayments); }
function liabilityTotals(liability) { return computeLiabilityTotals(liability, state.liabilityPayments); }

function renderLoansTab() {
  const loans = state.loans;
  const payments = state.loanPayments;

  const totals = new Map();
  loans.forEach(l => totals.set(l.id, loanTotals(l)));

  let outTaken = 0, outGiven = 0, activeTaken = 0, activeGiven = 0, emiOutflow = 0;
  loans.forEach(l => {
    const t = totals.get(l.id);
    if (loanDirectionLabel(l.direction) === 'Given') {
      outGiven += t.outstanding;
      if (!t.closed) activeGiven++;
    } else {
      outTaken += t.outstanding;
      if (!t.closed) { activeTaken++; emiOutflow += Number(l.emi || 0); }
    }
  });
  const interestPaidAll = payments.reduce((s, p) => s + Number(p.interest || 0), 0);
  const totalPaidAll = payments.reduce((s, p) => s + Number(p.amount || 0), 0);

  const loanKpi = (label, value, sub, colorClass) => `
    <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm">
      <p class="text-xs font-medium text-slate-500 uppercase tracking-wide">${label}</p>
      <p class="mt-2 text-xl font-bold ${colorClass} tabular-nums">${value}</p>
      <p class="mt-1 text-xs text-slate-500">${sub}</p>
    </div>`;
  const kpiHost = $('loan-kpi-cards');
  if (kpiHost) {
    kpiHost.innerHTML =
      loanKpi('Loans Taken — Outstanding', formatINR(outTaken), `${activeTaken} active loan${activeTaken === 1 ? '' : 's'}`, 'text-rose-600') +
      loanKpi('Loans Given — Receivable', formatINR(outGiven), `${activeGiven} active loan${activeGiven === 1 ? '' : 's'}`, 'text-emerald-600') +
      loanKpi('Monthly EMI Outflow', formatINR(emiOutflow), 'Active loans taken', 'text-amber-600') +
      loanKpi('Interest Paid So Far', formatINR(interestPaidAll), `${payments.length} payment${payments.length === 1 ? '' : 's'} • ${formatINR(totalPaidAll)} total`, 'text-slate-900');
  }

  // Loans ledger — hierarchical: Loan → Financial Year → monthly payments
  const lq = ($('loan-search').value || '').toLowerCase();
  const lfDir = $('loan-filter-direction').value;
  const pq = ($('lpay-search').value || '').toLowerCase();
  const pfLoan = $('lpay-filter-loan').value;
  const pfMonth = $('lpay-filter-month').value;

  const paymentPassesFilters = (p, loan) => {
    const name = loan ? loan.name : (p.loanName || '');
    if (pfLoan && !(p.loanId ? p.loanId === pfLoan : (loan && loan.id === pfLoan))) return false;
    if (pfMonth && getMonthKey(p.date) !== pfMonth) return false;
    if (pq && ![name, p.notes, p.mode].some(v => String(v || '').toLowerCase().includes(pq))) return false;
    return true;
  };

  // Group payments under their loan; orphans (loan removed from ledger) get a
  // synthetic non-editable group keyed by loan name.
  const paymentsByLoan = new Map();
  payments.forEach(p => {
    const loan = loanForPayment(p, loans);
    const key = loan ? loan.id : `orphan::${p.loanName || 'Unknown loan'}`;
    if (!paymentsByLoan.has(key)) paymentsByLoan.set(key, { loan, payments: [] });
    paymentsByLoan.get(key).payments.push(p);
  });

  const filteredLoans = loans.filter(l =>
    (!lfDir || loanDirectionLabel(l.direction) === lfDir) &&
    (!lq || [l.name, l.counterparty, l.notes, l.owner].some(v => String(v || '').toLowerCase().includes(lq)))
  );
  // Keep orphan groups visible when no loan filters are active (or when their
  // name matches the search).
  const orphanEntries = [...paymentsByLoan.entries()]
    .filter(([key]) => String(key).startsWith('orphan::'))
    .filter(([, g]) => g.payments.some(p => paymentPassesFilters(p, null)))
    .filter(([, g]) => !lq || g.payments.some(p => String(p.loanName || '').toLowerCase().includes(lq)));

  const chevronSvg = (expanded) => `<svg class="w-4 h-4 transition-transform ${expanded ? 'rotate-90' : ''}" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24" aria-hidden="true"><path stroke-linecap="round" stroke-linejoin="round" d="M9 5l7 7-7 7" /></svg>`;

  const renderPaymentRow = (p, loan) => {
    const dir = loan ? loanDirectionLabel(loan.direction) : '';
    const dirBadge = dir === 'Given' ? 'bg-emerald-50 text-emerald-700' : (dir === 'Taken' ? 'bg-rose-50 text-rose-700' : 'bg-slate-100 text-slate-600');
    const actionWord = dir === 'Given' ? 'Received' : (dir === 'Taken' ? 'Paid' : 'Payment');
    return `
      <tr class="hover:bg-slate-50 transition">
        <td class="px-3 py-2 text-xs text-slate-600 whitespace-nowrap">${escapeHtml(p.date)}</td>
        <td class="px-3 py-2"><span class="px-2 py-0.5 rounded-full text-[10px] font-medium ${dirBadge}">${actionWord}</span></td>
        <td class="px-3 py-2 text-right tabular-nums font-semibold whitespace-nowrap ${dir === 'Given' ? 'text-emerald-600' : 'text-rose-600'}">${formatINR(p.amount)}</td>
        <td class="px-3 py-2 text-right tabular-nums text-xs text-slate-700 whitespace-nowrap">${formatINR(p.principal)}</td>
        <td class="px-3 py-2 text-right tabular-nums text-xs text-slate-600 whitespace-nowrap">${formatINR(p.interest)}</td>
        <td class="px-3 py-2 text-xs text-slate-500 whitespace-nowrap">${escapeHtml(p.mode || '—')}</td>
        <td class="px-3 py-2 text-xs whitespace-nowrap"><span class="px-2 py-0.5 rounded-full text-[10px] font-medium ${p.paidBy === 'Dheeraj Parents' ? 'bg-violet-50 text-violet-700' : 'bg-sky-50 text-sky-700'}">${escapeHtml(p.paidBy || 'Dheeraj')}</span></td>
        <td class="px-3 py-2 text-xs text-slate-500">${escapeHtml(p.notes || '—')}</td>
        ${updatedCell(p)}
        ${actionsCell('loanPayment', p.id, { editable: true })}
      </tr>`;
  };

  const renderFyBlock = (loan, fyKey, fyPayments, canManage) => {
    const fyLabel = fyKey === '__none__' ? 'No date' : formatFY(fyKey);
    const expanded = state.expandedLoanFYs.has(`${loan.id || fyKey}::${fyKey}`);
    const fyKeyAttr = escapeHtml(`${loan.id || fyKey}::${fyKey}`);
    const totAmt = round2(fyPayments.reduce((s, p) => s + (Number(p.amount) || 0), 0));
    const totPrin = round2(fyPayments.reduce((s, p) => s + (Number(p.principal) || 0), 0));
    const totInt = round2(fyPayments.reduce((s, p) => s + (Number(p.interest) || 0), 0));
    return `
      <div class="rounded-xl border border-slate-200 overflow-hidden">
        <div class="flex flex-wrap items-center gap-x-3 gap-y-1.5 px-3 py-2 bg-slate-50">
          <button type="button" data-action="toggle-loan-fy" data-key="${fyKeyAttr}" aria-expanded="${expanded}" class="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-700 hover:text-indigo-700 transition">
            ${chevronSvg(expanded)}<span>${escapeHtml(fyLabel)}</span>
          </button>
          <span class="text-[11px] text-slate-400">${fyPayments.length} payment${fyPayments.length === 1 ? '' : 's'}</span>
          <span class="ml-auto flex flex-wrap items-center gap-x-4 gap-y-1 text-[11px] tabular-nums">
            <span class="text-slate-500">Total <b class="text-slate-800">${formatINR(totAmt)}</b></span>
            <span class="text-slate-500">Principal <b class="text-slate-800">${formatINR(totPrin)}</b></span>
            <span class="text-slate-500">Interest <b class="text-amber-700">${formatINR(totInt)}</b></span>
          </span>
          ${canManage ? `
          <span class="flex items-center gap-1.5">
            <button type="button" data-action="lpay-add" data-loan="${escapeHtml(loan.id)}" data-fy="${escapeHtml(fyKey)}" class="text-[11px] font-semibold text-emerald-600 hover:text-emerald-800 whitespace-nowrap" title="Add a payment in ${escapeHtml(fyLabel)}">+ Add</button>
            ${fyPayments.length ? `<button type="button" data-action="lpay-fy-delete" data-loan="${escapeHtml(loan.id)}" data-fy="${escapeHtml(fyKey)}" class="text-[11px] font-semibold text-rose-500 hover:text-rose-700 whitespace-nowrap" title="Delete all ${fyPayments.length} payment${fyPayments.length === 1 ? '' : 's'} in ${escapeHtml(fyLabel)}">Delete FY</button>` : ''}
          </span>` : ''}
        </div>
        ${expanded ? `
        <div class="overflow-x-auto">
          <table class="w-full text-left text-xs">
            <thead class="bg-white text-[10px] font-semibold text-slate-500 uppercase tracking-wider border-b border-slate-100">
              <tr>
                <th class="px-3 py-1.5">Date</th>
                <th class="px-3 py-1.5">Type</th>
                <th class="px-3 py-1.5 text-right">Amount</th>
                <th class="px-3 py-1.5 text-right">Principal</th>
                <th class="px-3 py-1.5 text-right">Interest</th>
                <th class="px-3 py-1.5">Mode</th>
                <th class="px-3 py-1.5">Paid By</th>
                <th class="px-3 py-1.5">Notes</th>
                <th class="px-3 py-1.5">Last Updated</th>
                <th class="px-3 py-1.5 text-right">Actions</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-100">
              ${fyPayments.map(p => renderPaymentRow(p, loan)).join('')}
            </tbody>
          </table>
        </div>` : ''}
      </div>`;
  };

  const renderLoanSection = (loan, isOrphan, groupPayments) => {
    const groupKey = isOrphan ? `orphan::${loan.name}` : loan.id;
    const expanded = state.expandedLoans.has(groupKey);
    const t = isOrphan
      ? { principal: 0, totalPaid: 0, principalPaid: 0, interestPaid: 0, outstanding: 0, closed: true }
      : totals.get(loan.id);
    const dir = isOrphan ? '' : loanDirectionLabel(loan.direction);
    const dirBadge = dir === 'Given' ? 'bg-emerald-50 text-emerald-700' : (dir === 'Taken' ? 'bg-rose-50 text-rose-700' : 'bg-slate-100 text-slate-600');
    const paidPct = t.principal > 0 ? Math.min(100, (t.principalPaid / t.principal) * 100) : 0;
    const statusBadge = t.closed ? 'bg-emerald-50 text-emerald-700' : 'bg-amber-50 text-amber-700';

    // Split this loan's payments into FY buckets (filtered), newest FY first.
    const fyMap = new Map();
    groupPayments.filter(p => paymentPassesFilters(p, isOrphan ? null : loan)).forEach(p => {
      const fy = fyForDate(p.date) || '__none__';
      if (!fyMap.has(fy)) fyMap.set(fy, []);
      fyMap.get(fy).push(p);
    });
    const fyKeys = [...fyMap.keys()].sort((a, b) => (a === '__none__' ? 1 : b === '__none__' ? -1 : b.localeCompare(a)));

    const loanCell = isOrphan
      ? `<div class="font-medium text-slate-900">${escapeHtml(loan.name)}</div>
         <div class="text-xs text-rose-500">Loan no longer in ledger</div>`
      : `<div class="font-medium text-slate-900">${escapeHtml(loan.name)}</div>
         <div class="text-xs text-slate-400">${escapeHtml(loan.counterparty || '—')}${Number(loan.tenure) > 0 ? ` • ${Number(loan.tenure)} mo` : ''}</div>
         ${loan.notes ? `<div class="text-[11px] text-slate-400 mt-0.5">${escapeHtml(loan.notes)}</div>` : ''}`;

    let html = `
      <tr class="hover:bg-slate-50 transition align-top ${expanded ? 'bg-indigo-50/30' : ''}">
        <td class="px-4 py-3 min-w-[180px]">
          <div class="flex items-start gap-1.5">
            <button type="button" data-action="toggle-loan" data-id="${escapeHtml(groupKey)}" aria-expanded="${expanded}" class="mt-0.5 inline-flex items-center justify-center w-6 h-6 rounded-md text-indigo-600 hover:bg-indigo-50 transition shrink-0" title="${expanded ? 'Collapse' : 'Expand'} loan">
              ${chevronSvg(expanded)}
            </button>
            <div>${loanCell}</div>
          </div>
        </td>
        <td class="px-4 py-3"><span class="px-2 py-0.5 rounded-full text-xs font-medium ${dirBadge}">${isOrphan ? '—' : dir}</span></td>
        <td class="px-4 py-3 text-xs text-slate-600">${escapeHtml(isOrphan ? '—' : (loan.owner || '—'))}</td>
        <td class="px-4 py-3 text-right tabular-nums text-slate-900 font-medium whitespace-nowrap">${isOrphan ? '—' : formatINR(loan.principal)}</td>
        <td class="px-4 py-3 text-right tabular-nums text-xs text-slate-600 whitespace-nowrap">${!isOrphan && Number(loan.rate) > 0 ? `${Number(loan.rate).toFixed(2)}%` : '—'}</td>
        <td class="px-4 py-3 text-right tabular-nums text-xs text-slate-600 whitespace-nowrap">${!isOrphan && Number(loan.emi) > 0 ? formatINR(loan.emi) : '—'}</td>
        <td class="px-4 py-3 text-right tabular-nums min-w-[130px]">
          ${isOrphan ? '<span class="text-xs text-slate-400">—</span>' : `
          <div class="text-xs font-semibold text-slate-800">${formatINR(t.totalPaid)}</div>
          <div class="text-[11px] text-slate-400">Principal ${formatINR(t.principalPaid)}</div>
          <div class="mt-1 w-full h-1.5 bg-slate-100 rounded-full overflow-hidden">
            <div class="h-full ${dir === 'Given' ? 'bg-emerald-500' : 'bg-indigo-500'} rounded-full" style="width:${paidPct.toFixed(1)}%"></div>
          </div>`}
        </td>
        <td class="px-4 py-3 text-right tabular-nums font-semibold whitespace-nowrap ${isOrphan ? 'text-slate-400' : (t.closed ? 'text-slate-400' : 'text-rose-600')}">${isOrphan ? '—' : formatINR(t.outstanding)}</td>
        <td class="px-4 py-3"><span class="px-2 py-0.5 rounded-full text-xs font-medium ${statusBadge}">${isOrphan ? 'Orphaned' : (t.closed ? 'Closed' : 'Active')}</span></td>
        ${isOrphan ? '<td class="px-4 py-3"></td>' : updatedCell(loan)}
        <td class="px-4 py-3 text-right whitespace-nowrap">
          ${isOrphan ? '' : actionsCell('loan', loan.id, { editable: true })}
        </td>
      </tr>`;

    if (expanded) {
      const fyBlocks = fyKeys.length
        ? fyKeys.map(fy => renderFyBlock(loan, fy, fyMap.get(fy).slice().sort((a, b) => String(a.date).localeCompare(String(b.date))), !isOrphan)).join('')
        : `<p class="px-3 py-3 text-xs text-slate-400">No payments logged yet — use “+ Add” on a financial year or the payment form above.</p>`;
      html += `
      <tr class="bg-slate-50/60">
        <td colspan="11" class="px-4 pb-4 pt-2">
          <div class="space-y-2">${fyBlocks}</div>
        </td>
      </tr>`;
    }
    return html;
  };

  const rowsHtml = [];
  filteredLoans.forEach(l => {
    const g = paymentsByLoan.get(l.id);
    rowsHtml.push(renderLoanSection(l, false, g ? g.payments : []));
  });
  orphanEntries.forEach(([, g]) => {
    const name = g.payments[0] && g.payments[0].loanName ? g.payments[0].loanName : 'Unknown loan';
    rowsHtml.push(renderLoanSection({ id: `orphan::${name}`, name }, true, g.payments));
  });

  $('loan-table-body').innerHTML = rowsHtml.length ? rowsHtml.join('') : `<tr><td colspan="11" class="px-4 py-8 text-center text-xs text-slate-400">${loans.length ? 'No loans match your filters.' : 'No loans yet — add a loan above to start tracking EMIs and repayments.'}</td></tr>`;

  updateLoanPaymentPreview();
}

// ---------- LIABILITIES & FY REPAYMENTS (merged debt tab) -----------------------------
function renderLiabilityChart() {
  const canvas = $('chart-liability-fy');
  if (!canvas) return;
  if (state.charts.liabilityFy) {
    state.charts.liabilityFy.destroy();
    delete state.charts.liabilityFy;
  }
  const wrap = canvas.parentElement;
  const buckets = computeLiabilityFyTotals(state.liabilityPayments || []);
  const emptyEl = wrap ? wrap.querySelector('.chart-empty') : null;
  if (!buckets.length) {
    canvas.classList.add('hidden');
    if (wrap && !emptyEl) {
      const el = document.createElement('div');
      el.className = 'chart-empty absolute inset-0 flex flex-col items-center justify-center gap-1 text-center text-xs text-slate-400';
      el.innerHTML = '<span class="font-medium text-slate-500">No repayment data yet</span><span>Add a fiscal year repayment summary to see this chart.</span>';
      wrap.appendChild(el);
    }
    return;
  }
  canvas.classList.remove('hidden');
  if (emptyEl) emptyEl.remove();
  const tab = $('tab-loans');
  if (!tab || tab.classList.contains('hidden') || typeof globalThis.Chart === 'undefined') return;
  state.charts.liabilityFy = new globalThis.Chart(canvas, {
    type: 'bar',
    data: {
      labels: buckets.map(b => formatFY(b.fy)),
      datasets: [
        { label: 'Principal', data: buckets.map(b => b.principal), backgroundColor: '#4f46e5', borderRadius: 6, stack: 'repayment' },
        { label: 'Interest', data: buckets.map(b => b.interest), backgroundColor: '#f59e0b', borderRadius: 6, stack: 'repayment' }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { position: 'top', labels: { boxWidth: 10, font: { size: 11 } } },
        tooltip: {
          callbacks: {
            label: ctx => `${ctx.dataset.label}: ${formatINR2(ctx.raw)}`
          }
        }
      },
      scales: {
        x: { stacked: true, grid: { display: false } },
        y: {
          stacked: true,
          beginAtZero: true,
          grid: { color: chartGridColor() },
          ticks: { callback: value => '₹' + Number(value).toLocaleString('en-IN', { maximumFractionDigits: 0 }) }
        }
      }
    }
  });
}

function updateLiabilityPaymentPreview() {
  const pEl = $('lia-pay-principal');
  const iEl = $('lia-pay-interest');
  const out = $('lia-pay-total-preview');
  if (!pEl || !iEl || !out) return;
  const total = round2(Math.max(0, Number(pEl.value) || 0) + Math.max(0, Number(iEl.value) || 0));
  out.textContent = formatINR2(total);
}

function normalizeMonthValueSafe(raw) {
  const s = String(raw == null ? '' : raw).trim();
  if (!s) return '';
  const m = /^(\d{4})-(\d{2})/.exec(s);
  return m ? `${m[1]}-${m[2]}` : s;
}

function renderLiabilitiesTab() {
  const liabilities = state.liabilities || [];
  const payments = state.liabilityPayments || [];
  const loans = state.loans || [];
  const loanPayments = state.loanPayments || [];
  const liabilitiesOutstanding = round2(liabilities.reduce((s, l) => s + (Number(l.outstanding) || 0), 0));
  const liabilityPrincipalPaid = round2(payments.reduce((s, p) => s + (Number(p.principal) || 0), 0));
  const liabilityInterestPaid = round2(payments.reduce((s, p) => s + (Number(p.interest) || 0), 0));

  let loansTakenOutstanding = 0;
  let loansGivenOutstanding = 0;
  let activeTakenCount = 0;
  let takenLoanCount = 0;
  let emiOutflow = 0;
  loans.forEach(l => {
    const t = loanTotals(l);
    if (loanDirectionLabel(l.direction) === 'Given') {
      loansGivenOutstanding += t.outstanding;
    } else {
      takenLoanCount++;
      loansTakenOutstanding += t.outstanding;
      if (!t.closed) {
        activeTakenCount++;
        emiOutflow += Number(l.emi) || 0;
      }
    }
  });
  loansTakenOutstanding = round2(loansTakenOutstanding);
  loansGivenOutstanding = round2(loansGivenOutstanding);
  emiOutflow = round2(emiOutflow);

  const takenLoanPayments = loanPayments.filter(p => {
    const loan = loanForPayment(p, loans);
    return !!loan && loanDirectionLabel(loan.direction) === 'Taken';
  });
  const loanPrincipalPaid = round2(takenLoanPayments.reduce((s, p) => s + (Number(p.principal) || 0), 0));
  const loanInterestPaid = round2(takenLoanPayments.reduce((s, p) => s + (Number(p.interest) || 0), 0));
  const principalPaid = round2(liabilityPrincipalPaid + loanPrincipalPaid);
  const interestPaid = round2(liabilityInterestPaid + loanInterestPaid);
  const totalPaid = round2(principalPaid + interestPaid);
  const totalDebt = round2(liabilitiesOutstanding + loansTakenOutstanding);
  const debtRecordCount = payments.length + takenLoanPayments.length;
  const latestAsOf = liabilities.map(l => normalizeMonthValueSafe(l.asOf)).filter(Boolean).sort().pop() || '';
  const interestShare = totalPaid > 0 ? (interestPaid / totalPaid) * 100 : 0;

  const kpiHost = $('liability-kpi-cards');
  if (kpiHost) {
    const kpi = (label, value, sub, color) => `
      <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm">
        <p class="text-xs font-medium text-slate-500 uppercase tracking-wide">${label}</p>
        <p class="mt-2 text-xl font-bold ${color} tabular-nums">${value}</p>
        <p class="mt-1 text-xs text-slate-500">${sub}</p>
      </div>`;
    kpiHost.innerHTML =
      kpi('Total Debt', formatINR2(totalDebt), `${liabilities.length} liabilit${liabilities.length === 1 ? 'y' : 'ies'} + ${activeTakenCount} loan${activeTakenCount === 1 ? '' : 's'} taken`, 'text-rose-600') +
      kpi('Loans Taken — Outstanding', formatINR2(loansTakenOutstanding), `${takenLoanCount} loan${takenLoanCount === 1 ? '' : 's'} taken`, 'text-rose-600') +
      kpi('Liabilities Balance', formatINR2(liabilitiesOutstanding), `${liabilities.length} liabilit${liabilities.length === 1 ? 'y' : 'ies'}${latestAsOf ? ` • as of ${formatMonthLabel(latestAsOf)}` : ''}`, 'text-indigo-600') +
      kpi('Principal Paid', formatINR2(principalPaid), `${debtRecordCount} repayment record${debtRecordCount === 1 ? '' : 's'}`, 'text-indigo-600') +
      kpi('Interest Paid', formatINR2(interestPaid), `${interestShare.toFixed(1)}% of total payments`, 'text-amber-600') +
      kpi('Total Debt Serviced', formatINR2(totalPaid), 'Principal + Interest paid', 'text-slate-900');
  }

  const snapshot = $('liability-snapshot');
  if (snapshot) {
    if (!liabilities.length && !loans.length) {
      snapshot.innerHTML = '<p class="text-xs text-slate-400">No loans or liabilities tracked yet. Add one above to see the debt snapshot.</p>';
    } else {
      const countFY = new Set(payments.map(p => parseFYInput(p.fy) || String(p.fy || '').trim()).filter(Boolean)).size;
      snapshot.innerHTML = `
        <p class="text-xs font-medium uppercase tracking-wide text-slate-400">Total Debt</p>
        <p class="mt-1 text-2xl font-bold text-rose-600 tabular-nums">${formatINR2(totalDebt)}</p>
        <p class="mt-1 text-xs text-slate-500">${latestAsOf ? `Liability balances as of ${formatMonthLabel(latestAsOf)}` : 'Loans taken + liability balances'}</p>
        <div class="mt-4 space-y-2.5 text-xs">
          <div class="flex items-center justify-between gap-2">
            <span class="text-slate-500">Loans taken outstanding</span>
            <span class="font-semibold text-slate-800 tabular-nums">${formatINR2(loansTakenOutstanding)}</span>
          </div>
          <div class="flex items-center justify-between gap-2">
            <span class="text-slate-500">Liability balances</span>
            <span class="font-semibold text-slate-800 tabular-nums">${formatINR2(liabilitiesOutstanding)}</span>
          </div>
          <div class="flex items-center justify-between gap-2">
            <span class="text-slate-500">Loans given receivable</span>
            <span class="font-semibold text-emerald-600 tabular-nums">${formatINR2(loansGivenOutstanding)}</span>
          </div>
          <div class="flex items-center justify-between gap-2">
            <span class="text-slate-500">Monthly EMI outflow</span>
            <span class="font-semibold text-slate-800 tabular-nums">${formatINR2(emiOutflow)}</span>
          </div>
          <div class="flex items-center justify-between gap-2 pt-2 border-t border-slate-100">
            <span class="text-slate-500">Principal repaid</span>
            <span class="font-semibold text-slate-800 tabular-nums">${formatINR2(principalPaid)}</span>
          </div>
          <div class="flex items-center justify-between gap-2">
            <span class="text-slate-500">Interest paid</span>
            <span class="font-semibold text-slate-800 tabular-nums">${formatINR2(interestPaid)}</span>
          </div>
          <div class="flex items-center justify-between gap-2">
            <span class="text-slate-500">Total repaid</span>
            <span class="font-semibold text-slate-800 tabular-nums">${formatINR2(totalPaid)}</span>
          </div>
          <div class="flex items-center justify-between gap-2 pt-2 border-t border-slate-100">
            <span class="text-slate-500">Interest share</span>
            <span class="font-semibold text-amber-600 tabular-nums">${interestShare.toFixed(1)}%</span>
          </div>
          <div class="flex items-center justify-between gap-2">
            <span class="text-slate-500">Repayment records</span>
            <span class="font-semibold text-slate-800 tabular-nums">${debtRecordCount}</span>
          </div>
          <div class="flex items-center justify-between gap-2">
            <span class="text-slate-500">Fiscal years tracked</span>
            <span class="font-semibold text-slate-800 tabular-nums">${countFY}</span>
          </div>
        </div>
      `;
    }
  }

  renderLiabilityChart();

  // Liabilities ledger
  const lq = ($('lia-search').value || '').toLowerCase();
  const filteredLiabilities = liabilities.filter(l => !lq ||
    [l.name, l.type, l.lender, l.owner, l.asOf, l.notes].some(v => String(v || '').toLowerCase().includes(lq)));
  const lTbody = $('liability-table-body');
  if (lTbody) {
    lTbody.innerHTML = filteredLiabilities.length ? filteredLiabilities.map(l => {
      const t = liabilityTotals(l);
      return `
        <tr class="hover:bg-slate-50 transition">
          <td class="px-4 py-3">
            <div class="font-medium text-slate-900">${escapeHtml(l.name || 'Untitled')}</div>
            ${l.notes ? `<div class="text-xs text-slate-400">${escapeHtml(l.notes)}</div>` : ''}
          </td>
          <td class="px-4 py-3"><span class="px-2 py-0.5 rounded-full text-xs font-medium bg-rose-50 text-rose-700">${escapeHtml(l.type || 'Debt')}</span></td>
          <td class="px-4 py-3 text-xs text-slate-600">${escapeHtml(l.lender || '—')}</td>
          <td class="px-4 py-3 text-xs text-slate-600">${escapeHtml(l.owner || '—')}</td>
          <td class="px-4 py-3 text-right font-semibold text-rose-600 tabular-nums whitespace-nowrap">${formatINR2(l.outstanding)}</td>
          <td class="px-4 py-3 text-xs text-slate-600 whitespace-nowrap">${escapeHtml(formatMonthLabel(l.asOf))}</td>
          <td class="px-4 py-3 text-right text-xs text-slate-700 tabular-nums whitespace-nowrap">${formatINR2(t.principalPaid)}</td>
          <td class="px-4 py-3 text-right text-xs text-slate-700 tabular-nums whitespace-nowrap">${formatINR2(t.interestPaid)}</td>
          ${updatedCell(l)}
          ${actionsCell('liability', l.id, { editable: true })}
        </tr>`;
    }).join('') : `<tr><td colspan="10" class="px-4 py-8 text-center text-xs text-slate-400">${liabilities.length ? 'No liabilities match your search.' : 'No liabilities yet — add your first liability using the form above.'}</td></tr>`;
  }

  // Fiscal year repayment ledger
  const pq = ($('lia-pay-search').value || '').toLowerCase();
  const pfLia = $('lia-pay-filter-liability').value || '';
  const filteredPayments = payments.filter(p => {
    const liability = liabilityById(p.liabilityId);
    const name = (liability && liability.name) || p.liabilityName || '';
    let matchesLiability = true;
    if (pfLia) {
      if (p.liabilityId) matchesLiability = p.liabilityId === pfLia;
      else {
        const selected = liabilityById(pfLia);
        matchesLiability = !!selected && String(p.liabilityName || '') === String(selected.name || '');
      }
    }
    return matchesLiability && (!pq ||
      [formatFY(p.fy), p.fy, name, p.notes].some(v => String(v || '').toLowerCase().includes(pq)));
  }).slice().sort((a, b) => {
    const fa = parseFYInput(a.fy) || String(a.fy || '');
    const fb = parseFYInput(b.fy) || String(b.fy || '');
    return fa.localeCompare(fb) || String(a.liabilityName || '').localeCompare(String(b.liabilityName || ''));
  });

  const pTbody = $('liability-payment-table-body');
  if (pTbody) {
    pTbody.innerHTML = filteredPayments.length ? filteredPayments.map(p => {
      const liability = liabilityById(p.liabilityId);
      const name = (liability && liability.name) || p.liabilityName || 'Unknown liability';
      const principal = Number(p.principal) || 0;
      const interest = Number(p.interest) || 0;
      return `
        <tr class="hover:bg-slate-50 transition">
          <td class="px-4 py-3 font-semibold text-slate-900 whitespace-nowrap">${escapeHtml(formatFY(p.fy))}</td>
          <td class="px-4 py-3">
            <div class="font-medium text-slate-900">${escapeHtml(name)}</div>
            ${!liability ? '<div class="text-xs text-rose-500">Liability no longer in ledger</div>' : ''}
          </td>
          <td class="px-4 py-3 text-right tabular-nums text-xs text-slate-700 whitespace-nowrap">${formatINR2(principal)}</td>
          <td class="px-4 py-3 text-right tabular-nums text-xs text-amber-700 whitespace-nowrap">${formatINR2(interest)}</td>
          <td class="px-4 py-3 text-right font-semibold tabular-nums text-slate-900 whitespace-nowrap">${formatINR2(principal + interest)}</td>
          <td class="px-4 py-3 text-xs text-slate-500">${escapeHtml(p.notes || '—')}</td>
          ${updatedCell(p)}
          ${deleteCell('liabilityPayment', p.id)}
        </tr>`;
    }).join('') : `<tr><td colspan="8" class="px-4 py-8 text-center text-xs text-slate-400">${payments.length ? 'No FY repayments match your filters.' : 'No fiscal year repayments recorded yet — add the principal and interest components using the form above.'}</td></tr>`;
  }

  const pFoot = $('liability-payment-table-foot');
  if (pFoot) {
    if (filteredPayments.length) {
      const fPrincipal = round2(filteredPayments.reduce((s, p) => s + (Number(p.principal) || 0), 0));
      const fInterest = round2(filteredPayments.reduce((s, p) => s + (Number(p.interest) || 0), 0));
      const fTotal = round2(fPrincipal + fInterest);
      pFoot.innerHTML = `
        <tr>
          <td colspan="2" class="px-4 py-3 text-xs font-semibold uppercase tracking-wide text-slate-500">Totals (${filteredPayments.length} ${filteredPayments.length === 1 ? 'entry' : 'entries'})</td>
          <td class="px-4 py-3 text-right text-xs font-bold text-slate-900 tabular-nums whitespace-nowrap">${formatINR2(fPrincipal)}</td>
          <td class="px-4 py-3 text-right text-xs font-bold text-amber-700 tabular-nums whitespace-nowrap">${formatINR2(fInterest)}</td>
          <td class="px-4 py-3 text-right text-xs font-bold text-slate-900 tabular-nums whitespace-nowrap">${formatINR2(fTotal)}</td>
          <td colspan="3"></td>
        </tr>`;
    } else {
      pFoot.innerHTML = '';
    }
  }

  updateLiabilityPaymentPreview();
}

// ---------- TAB 8: CATEGORIES & LISTS -----------------------------------------------------
function renderCategoriesTab() {
  const grid = $('categories-grid');
  if (!grid) return;
  const drafts = {};
  let focusedKey = '';
  grid.querySelectorAll('form[data-list-form]').forEach(form => {
    const key = form.dataset.listForm;
    const input = form.querySelector('input');
    if (input && input.value) drafts[key] = input.value;
    if (input && document.activeElement === input) focusedKey = key;
  });
  grid.innerHTML = LIST_META.map(m => {
    const items = state.lists[m.key] || [];
    return `
      <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm flex flex-col" data-list-card="${escapeHtml(m.key)}">
        <h3 class="text-sm font-semibold text-slate-900 mb-3">${escapeHtml(m.title)}</h3>
        <div class="flex flex-wrap gap-1.5 mb-4 flex-1 content-start">
          ${items.map((item, idx) => `
            <span class="inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-xs font-medium ${m.badge}">
              ${escapeHtml(item)}
              <button type="button" data-action="remove-list-item" data-key="${escapeHtml(m.key)}" data-index="${idx}" class="hover:opacity-70 font-bold ml-0.5" title="Remove ${escapeHtml(item)}" aria-label="Remove ${escapeHtml(item)} from ${escapeHtml(m.title)}">×</button>
            </span>
          `).join('')}
        </div>
        <form data-list-form="${escapeHtml(m.key)}" class="flex gap-2 mt-auto pt-2 border-t border-slate-100">
          <input type="text" required maxlength="80" placeholder="Add new..." aria-label="Add new item to ${escapeHtml(m.title)}" class="flex-1 min-w-0 rounded-lg border border-slate-300 px-2.5 py-1.5 text-xs focus:ring-2 focus:ring-indigo-500 outline-none" />
          <button type="submit" class="px-3 py-1.5 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-xs font-semibold shrink-0">Add</button>
        </form>
      </div>
    `;
  }).join('');
  for (const [key, val] of Object.entries(drafts)) {
    const input = grid.querySelector(`form[data-list-form="${key}"] input`);
    if (input) input.value = val;
  }
  if (focusedKey) {
    const input = grid.querySelector(`form[data-list-form="${focusedKey}"] input`);
    if (input) input.focus();
  }
}

// ---------- TAB 9: ACTIVITY & ACCESS --------------------------------------------------------
function actionBadgeClass(action) {
  const a = String(action || '');
  if (/^Add\b/i.test(a)) return 'bg-emerald-50 text-emerald-700';
  if (/^Delete\b/i.test(a)) return 'bg-rose-50 text-rose-700';
  if (/^Import\b/i.test(a)) return 'bg-indigo-50 text-indigo-700';
  if (/Lists/i.test(a)) return 'bg-amber-50 text-amber-800';
  return 'bg-slate-100 text-slate-700';
}

// Merges workbook Access Log rows with this device's access-key sessions.
// Both share the same sessionId, so duplicates collapse into one row; the
// workbook row wins for shared fields while local liveness fills the gaps.
function mergedAccessSessions() {
  const byId = new Map();
  for (const s of state.localSessions || []) {
    if (s && s.sessionId) byId.set(s.sessionId, { ...s });
  }
  for (const s of state.accessLog || []) {
    if (!s || !s.sessionId) continue;
    const local = byId.get(s.sessionId);
    if (!local) { byId.set(s.sessionId, { ...s }); continue; }
    const wb = { ...s };
    const localLast = Date.parse(local.lastSeenAt || '') || 0;
    const wbLast = Date.parse(wb.lastSeenAt || '') || 0;
    if (localLast > wbLast) wb.lastSeenAt = local.lastSeenAt;
    if (String(local.status).toLowerCase() === 'ended' && String(wb.status).toLowerCase() !== 'ended') {
      wb.status = 'Ended';
      wb.endedAt = local.endedAt || wb.endedAt || local.lastSeenAt;
      wb.timeSpent = local.timeSpent || wb.timeSpent;
      wb.timeSpentMinutes = local.timeSpentMinutes || wb.timeSpentMinutes;
    }
    byId.set(s.sessionId, wb);
  }
  return [...byId.values()];
}

function renderActivityTab() {
  const audit = state.auditLog || [];
  const access = mergedAccessSessions();
  const nowIso = new Date().toISOString();

  // ---- Summary cards ----
  const adds = audit.filter(ev => /^Add\b/i.test(ev.action || '')).length;
  const deletes = audit.filter(ev => /^Delete\b/i.test(ev.action || '')).length;
  const otherEvents = audit.length - adds - deletes;
  const sortedAuditAll = audit.slice().sort((a, b) => String(b.timestamp || '').localeCompare(String(a.timestamp || '')));
  const lastEv = sortedAuditAll[0] || null;
  const activeSessions = access.filter(s => String(s.status || '').toLowerCase() === 'active');
  let totalSeconds = 0;
  access.forEach(s => {
    if (String(s.status || '').toLowerCase() === 'active' && s.loginAt) {
      totalSeconds += minutesBetween(s.loginAt, nowIso).seconds;
    } else {
      totalSeconds += Math.round((Number(s.timeSpentMinutes) || 0) * 60);
    }
  });

  const activityCard = (label, value, sub, colorClass, valueClass = 'text-xl') => `
    <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm min-w-0">
      <p class="text-xs font-medium text-slate-500 uppercase tracking-wide">${label}</p>
      <p class="mt-2 ${valueClass} font-bold ${colorClass} tabular-nums truncate" title="${escapeHtml(value)}">${escapeHtml(value)}</p>
      <p class="mt-1 text-xs text-slate-500 leading-relaxed">${sub}</p>
    </div>`;

  const summaryHost = $('activity-summary-cards');
  if (summaryHost) {
    summaryHost.innerHTML =
      activityCard('Audit Events', String(audit.length), `${adds} added • ${deletes} deleted • ${otherEvents} list/import`, 'text-slate-900') +
      activityCard('Last Activity', lastEv ? (lastEv.user || '—') : 'No activity yet',
        lastEv ? `${escapeHtml(lastEv.action || 'Activity')} • ${escapeHtml(formatDateTime(lastEv.timestamp))}` : 'Add an entry to record the first event.', 'text-indigo-700', 'text-base') +
      activityCard('Access Sessions', String(access.length), `${activeSessions.length} active • ${access.length - activeSessions.length} ended`, 'text-emerald-700') +
      activityCard('Total Time Tracked', formatDuration(totalSeconds), `Across ${access.length} session${access.length === 1 ? '' : 's'}`, 'text-slate-900');
  }

  // ---- Audit log filters ----
  const auditSearchEl = $('audit-search');
  const auditFilterEl = $('audit-filter-action');
  const qAudit = (auditSearchEl ? auditSearchEl.value : '').trim().toLowerCase();
  const actions = [...new Set(audit.map(ev => ev.action).filter(Boolean))].sort((a, b) => a.localeCompare(b));
  if (auditFilterEl) {
    const prev = auditFilterEl.value;
    auditFilterEl.innerHTML = '<option value="">All Actions</option>' +
      actions.map(a => `<option value="${escapeHtml(a)}">${escapeHtml(a)}</option>`).join('');
    if (prev && actions.includes(prev)) auditFilterEl.value = prev;
  }
  const fAction = auditFilterEl ? auditFilterEl.value : '';
  const filteredAudit = sortedAuditAll.filter(ev => {
    if (fAction && ev.action !== fAction) return false;
    if (!qAudit) return true;
    return [ev.user, ev.email, ev.action, ev.ledger, ev.description, ev.details, ev.entryId, ev.eventId]
      .some(v => String(v || '').toLowerCase().includes(qAudit));
  });
  const auditCountEl = $('audit-count');
  if (auditCountEl) {
    auditCountEl.textContent = audit.length
      ? (filteredAudit.length === audit.length ? `${audit.length} event${audit.length === 1 ? '' : 's'}` : `${filteredAudit.length} of ${audit.length} events`)
      : '0 events';
  }
  const auditTbody = $('audit-table-body');
  if (auditTbody) {
    auditTbody.innerHTML = filteredAudit.length ? filteredAudit.map(ev => `
      <tr class="hover:bg-slate-50 transition align-top">
        <td class="px-4 py-3 text-xs text-slate-600 whitespace-nowrap">${escapeHtml(formatDateTime(ev.timestamp))}</td>
        <td class="px-4 py-3 text-xs">
          <div class="font-medium text-slate-800 whitespace-nowrap">${escapeHtml(ev.user || '—')}</div>
          ${ev.email ? `<div class="text-[11px] text-slate-400 break-all">${escapeHtml(ev.email)}</div>` : ''}
        </td>
        <td class="px-4 py-3 whitespace-nowrap"><span class="px-2 py-0.5 rounded-full text-[11px] font-semibold ${actionBadgeClass(ev.action)}">${escapeHtml(ev.action || '—')}</span></td>
        <td class="px-4 py-3 text-xs text-slate-600 whitespace-nowrap">${escapeHtml(ev.ledger || '—')}</td>
        <td class="px-4 py-3 text-xs text-slate-700 min-w-[200px]">
          <div class="leading-relaxed">${escapeHtml(ev.description || '—')}</div>
          ${ev.entryId ? `<div class="text-[10px] font-mono text-slate-400 mt-0.5 break-all">${escapeHtml(ev.entryId)}</div>` : ''}
        </td>
        <td class="px-4 py-3 text-xs text-slate-500 max-w-[280px] break-words">${escapeHtml(ev.details || '—')}</td>
      </tr>
    `).join('') : `<tr><td colspan="6" class="px-4 py-8 text-center text-xs text-slate-400">${audit.length ? 'No audit events match your filters.' : 'No activity recorded yet — add, delete, import or edit lists to see events here.'}</td></tr>`;
  }

  // ---- Access log filters ----
  const accessSearchEl = $('access-search');
  const accessFilterEl = $('access-filter-status');
  const qAccess = (accessSearchEl ? accessSearchEl.value : '').trim().toLowerCase();
  const fStatus = accessFilterEl ? accessFilterEl.value : '';
  const sortedAccess = access.slice().sort((a, b) => String(b.loginAt || '').localeCompare(String(a.loginAt || '')));
  const filteredAccess = sortedAccess.filter(s => {
    if (fStatus && String(s.status || '').toLowerCase() !== fStatus.toLowerCase()) return false;
    if (!qAccess) return true;
    return [s.user, s.email, s.status, s.sessionId].some(v => String(v || '').toLowerCase().includes(qAccess));
  });
  const accessCountEl = $('access-count');
  if (accessCountEl) {
    accessCountEl.textContent = access.length
      ? (filteredAccess.length === access.length ? `${access.length} session${access.length === 1 ? '' : 's'}` : `${filteredAccess.length} of ${access.length} sessions`)
      : '0 sessions';
  }
  const accessTbody = $('access-table-body');
  if (accessTbody) {
    accessTbody.innerHTML = filteredAccess.length ? filteredAccess.map(s => {
      const active = String(s.status || '').toLowerCase() === 'active';
      const timeSpent = active && s.loginAt ? minutesBetween(s.loginAt, nowIso).timeSpent : (s.timeSpent || '0s');
      const statusBadge = active ? 'bg-emerald-50 text-emerald-700' : 'bg-slate-100 text-slate-600';
      const mine = s.sessionId && s.sessionId === state.sessionId;
      return `
        <tr class="hover:bg-slate-50 transition">
          <td class="px-4 py-3 text-xs">
            <div class="font-medium text-slate-800 flex flex-wrap items-center gap-1.5">
              <span>${escapeHtml(s.user || '—')}</span>
              ${mine ? '<span class="px-1.5 py-0.5 rounded-full text-[10px] font-semibold bg-indigo-50 text-indigo-700">This device</span>' : ''}
            </div>
            ${s.email ? `<div class="text-[11px] text-slate-400 break-all">${escapeHtml(s.email)}</div>` : ''}
          </td>
          <td class="px-4 py-3 text-xs text-slate-600 whitespace-nowrap">${escapeHtml(formatDateTime(s.loginAt))}</td>
          <td class="px-4 py-3 text-xs text-slate-600 whitespace-nowrap">${escapeHtml(formatDateTime(s.lastSeenAt))}</td>
          <td class="px-4 py-3 text-xs text-slate-700 text-right tabular-nums whitespace-nowrap">${escapeHtml(timeSpent)}</td>
          <td class="px-4 py-3 whitespace-nowrap">
            <span class="inline-flex items-center gap-1.5 px-2 py-0.5 rounded-full text-xs font-medium ${statusBadge}">
              ${active ? '<span class="w-1.5 h-1.5 rounded-full bg-emerald-500"></span>' : ''}
              ${active ? 'Active' : escapeHtml(s.status || 'Ended')}
            </span>
          </td>
        </tr>`;
    }).join('') : `<tr><td colspan="5" class="px-4 py-8 text-center text-xs text-slate-400">${access.length ? 'No access sessions match your filters.' : 'No access sessions yet — your next sign-in with an access key will be recorded here (and synced to the workbook when GitHub is connected).'}</td></tr>`;
  }
}

// ---------- Dropdown population ----------------------------------------------------------
function populateAllDropdowns() {
  const fillSelect = (id, items, includeAllLabel = null) => {
    const el = $(id);
    if (!el) return;
    const list = Array.isArray(items) ? items : [];
    const prev = el.value;
    el.innerHTML = (includeAllLabel ? `<option value="">${escapeHtml(includeAllLabel)}</option>` : '') +
      list.map(i => `<option value="${escapeHtml(i)}">${escapeHtml(i)}</option>`).join('');
    if (prev && (list.includes(prev) || (includeAllLabel && prev === ''))) el.value = prev;
  };

  fillSelect('inc-owner', state.lists.owners);
  fillSelect('inc-source', state.lists.incomeSources);
  fillSelect('inc-filter-owner', state.lists.owners, 'All Owners');
  fillSelect('inc-filter-source', state.lists.incomeSources, 'All Sources');

  fillSelect('exp-tier', state.lists.expenseTiers);
  fillSelect('exp-category', state.lists.expenseCategories);
  fillSelect('exp-owner', state.lists.owners);
  fillSelect('exp-filter-tier', state.lists.expenseTiers, 'All Tiers');
  fillSelect('exp-filter-category', state.lists.expenseCategories, 'All Categories');
  fillSelect('exp-filter-owner', state.lists.owners, 'All Owners');

  fillSelect('mar-side', state.lists.marriageSides);
  fillSelect('mar-event', state.lists.marriageEvents);
  fillSelect('mar-type', state.lists.marriageExpenseTypes);
  fillSelect('mar-paid-by', state.lists.marriagePayers);
  fillSelect('mar-filter-side', state.lists.marriageSides, 'All (Whose Expense)');
  fillSelect('mar-filter-event', state.lists.marriageEvents, 'All Events');
  fillSelect('mar-filter-type', state.lists.marriageExpenseTypes, 'All Expense Types');
  fillSelect('mar-filter-payer', state.lists.marriagePayers, 'All Payers');

  fillSelect('inv-owner', state.lists.owners);
  fillSelect('inv-category', state.lists.corpusCategories);
  fillSelect('inv-filter-phase', ASSET_PHASES, 'All Phases / Buckets');
  fillSelect('inv-filter-owner', state.lists.owners, 'All Owners');
  fillSelect('inv-filter-category', state.lists.corpusCategories, 'All Categories');

  fillSelect('loan-owner', state.lists.owners);
  fillSelect('lia-owner', state.lists.owners);

  fillSelect('plan-owner', state.lists.owners);
  fillSelect('plan-filter-owner', state.lists.owners, 'All Owners');

  // Liability dropdown for logging FY repayment summaries (value = liability id).
  const liaSel = $('lia-pay-liability');
  if (liaSel) {
    const prev = liaSel.value;
    if (!state.liabilities.length) {
      liaSel.innerHTML = '<option value="">No liabilities yet — add one first</option>';
    } else {
      liaSel.innerHTML = state.liabilities.map(l =>
        `<option value="${escapeHtml(l.id)}">${escapeHtml(l.name)} (${formatINR2(l.outstanding)} outstanding)</option>`
      ).join('');
      if (prev && state.liabilities.some(l => l.id === prev)) liaSel.value = prev;
    }
  }

  // Liability filter for the FY repayments ledger.
  const liaFilterSel = $('lia-pay-filter-liability');
  if (liaFilterSel) {
    const prev = liaFilterSel.value;
    liaFilterSel.innerHTML = '<option value="">All Liabilities</option>' +
      state.liabilities.map(l => `<option value="${escapeHtml(l.id)}">${escapeHtml(l.name)}</option>`).join('');
    if (prev && state.liabilities.some(l => l.id === prev)) liaFilterSel.value = prev;
  }

  // Loan dropdown for logging payments (value = loan id, label shows live outstanding).
  const payLoanSel = $('lpay-loan');
  if (payLoanSel) {
    const prev = payLoanSel.value;
    if (!state.loans.length) {
      payLoanSel.innerHTML = '<option value="">No loans yet — add a loan first</option>';
    } else {
      payLoanSel.innerHTML = state.loans.map(l => {
        const out = loanTotals(l).outstanding;
        const status = out <= 0.009 ? 'Closed' : `Outstanding ${formatINR(out)}`;
        return `<option value="${escapeHtml(l.id)}">${escapeHtml(l.name)} (${loanDirectionLabel(l.direction)}) — ${status}</option>`;
      }).join('');
      if (prev && state.loans.some(l => l.id === prev)) payLoanSel.value = prev;
    }
  }

  // Loan filter for the payments ledger.
  const payFilterSel = $('lpay-filter-loan');
  if (payFilterSel) {
    const prev = payFilterSel.value;
    payFilterSel.innerHTML = '<option value="">All Loans</option>' +
      state.loans.map(l => `<option value="${escapeHtml(l.id)}">${escapeHtml(l.name)}</option>`).join('');
    if (prev && state.loans.some(l => l.id === prev)) payFilterSel.value = prev;
  }

  const months = [...new Set([
    ...state.income.map(r => getMonthKey(r.date)),
    ...state.expenses.map(r => getMonthKey(r.date)),
    ...state.marriageExpenses.map(r => getMonthKey(r.date)),
    ...state.investments.map(r => getMonthKey(r.date)),
    ...state.loanPayments.map(r => getMonthKey(r.date))
  ])].filter(Boolean);
  fillSelect('inc-filter-month', months, 'All Months');
  fillSelect('exp-filter-month', months, 'All Months');
  fillSelect('mar-filter-month', months, 'All Months');
  fillSelect('inv-filter-month', months, 'All Months');
  fillSelect('lpay-filter-month', months, 'All Months');
}

// ---------- Tab switching & global refresh ---------------------------------------------------
function switchTab(tabId) {
  const panel = $(`tab-${tabId}`);
  if (!panel) return;
  if ((tabId === 'activity' || tabId === 'access') && !isAdmin()) { switchTab('overview'); return; }
  document.querySelectorAll('.tab-panel').forEach(p => p.classList.add('hidden'));
  panel.classList.remove('hidden');

  document.querySelectorAll('.nav-tab').forEach(btn => {
    const active = btn.dataset.tab === tabId;
    const adminHidden = btn.hasAttribute('data-admin') && !isAdmin();
    btn.className = `nav-tab ${adminHidden ? 'hidden ' : ''}px-3.5 py-2.5 text-sm font-medium border-b-2 whitespace-nowrap transition ${
      active ? 'border-indigo-600 text-indigo-600' : 'border-transparent text-slate-600 hover:text-slate-900 hover:border-slate-300'
    }`;
    btn.setAttribute('aria-selected', active ? 'true' : 'false');
  });

  if (tabId === 'overview') renderOverview();
  if (tabId === 'income') renderIncomeTab();
  if (tabId === 'expenses') renderExpensesTab();
  if (tabId === 'marriage') renderMarriageTab();
  if (tabId === 'investments') renderInvestmentsTab();
  if (tabId === 'plans') renderFuturePlansTab();
  if (tabId === 'fire') renderFireTab();
  if (tabId === 'corpusiq') renderCorpusIqTab();
  if (tabId === 'loans') {
    renderLoansTab();
    renderLiabilitiesTab();
  }
  if (tabId === 'categories') renderCategoriesTab();
  if (tabId === 'projection') renderProjectionTab();
  if (tabId === 'activity' || tabId === 'access') renderActivityTab();
}

function updateWorkbookInfo() {
  const connected = state.connected;
  const pendingCount = pendingOpsForCurrentTarget().length;
  const cfg = activeConfigParsed();
  const setText = (id, text) => { const el = $(id); if (el) el.textContent = text; };

  setText('wb-info-repo', connected && cfg ? cfg.full : (state.localDiskSync ? 'Local dev server' : 'Not connected'));
  setText('wb-info-path', state.config.path || DEFAULT_WORKBOOK_PATH);
  setText('wb-info-branch', state.config.branch || DEFAULT_BRANCH);
  setText('wb-info-last-sync', state.lastSyncedAt
    ? formatDateTime(state.lastSyncedAt)
    : (connected ? 'Not synced yet' : (state.localDiskSavedAt ? formatDateTime(state.localDiskSavedAt) : 'Never')));

  let status = 'Workbook loaded from this site — edits are saved in this browser only. Use GitHub Sync to commit them to data/wealth-tracker.xlsx automatically.';
  if (!connected && state.localDiskSync) {
    if (state.localDiskError) {
      status = `Local file save failed: ${state.localDiskError}`;
    } else if (state.localDiskSaving) {
      status = 'Saving changes directly to data/wealth-tracker.xlsx…';
    } else {
      status = `Workbook loaded from this site — edits are saved directly to data/wealth-tracker.xlsx${state.localDiskSavedAt ? ` (last saved ${formatDateTime(state.localDiskSavedAt)})` : ''}.`;
    }
  }
  if (connected) {
    if (state.missingWorkbook) {
      status = `Workbook missing on GitHub — "${state.config.path}" was not found in ${state.config.repo}@${state.config.branch}. Use "Create workbook in repo" (nothing is overwritten).`;
    } else if (state.syncing) {
      status = state.conflictRetrying
        ? 'Another change landed on GitHub at the same time — refetching the latest workbook and replaying your changes…'
        : 'Syncing with GitHub…';
    } else if (state.syncError || state.isOnline === false) {
      status = `Sync problem: ${state.syncError || 'Browser is offline'}${pendingCount ? ` • ${pendingCount} change${pendingCount === 1 ? '' : 's'} queued locally` : ''}`;
    } else if (pendingCount > 0) {
      status = `${pendingCount} change${pendingCount === 1 ? '' : 's'} queued — saving to GitHub…`;
    } else {
      status = `Connected to ${state.config.repo} — every add, delete, list change and import commits the Excel workbook to GitHub.`;
    }
  }
  const statusEl = $('wb-info-status');
  if (statusEl) {
    statusEl.textContent = status;
    const statusIsError = (connected && (state.syncError || state.missingWorkbook || state.isOnline === false))
      || (!connected && !!state.localDiskError);
    statusEl.className = `text-xs mt-1 leading-relaxed ${statusIsError ? 'text-rose-600 font-medium' : 'text-slate-500'}`;
  }

  setText('wb-info-counts', [
    `Income ${state.income.length}`, `Expenses ${state.expenses.length}`,
    `Investments ${state.investments.length}`, `Loans ${state.loans.length}`, `Loan payments ${state.loanPayments.length}`,
    `Liabilities ${state.liabilities.length}`, `FY repayments ${state.liabilityPayments.length}`,
    `Audit ${state.auditLog.length}`, `Access ${mergedAccessSessions().length}`
  ].join(' · '));

  const openLink = $('btn-open-github');
  if (openLink) {
    if (connected && cfg && !state.missingWorkbook) {
      openLink.href = workbookHtmlUrl(cfg.owner, cfg.repo, cfg.branch, cfg.path);
      openLink.classList.remove('hidden');
      openLink.classList.add('inline-flex');
      openLink.title = `Open ${cfg.full}@${cfg.branch}:${cfg.path} on GitHub`;
    } else if (connected && cfg) {
      openLink.href = `https://github.com/${cfg.owner}/${cfg.repo}`;
      openLink.classList.remove('hidden');
      openLink.classList.add('inline-flex');
      openLink.title = `Open ${cfg.full} on GitHub (workbook not created yet)`;
    } else {
      openLink.classList.add('hidden');
      openLink.classList.remove('inline-flex');
    }
  }
}

function refreshAll() {
  syncStateFromWork();
  populateAllDropdowns();
  renderOverview();
  renderIncomeTab();
  renderExpensesTab();
  renderMarriageTab();
  renderInvestmentsTab();
  renderLoansTab();
  renderLiabilitiesTab();
  renderCategoriesTab();
  renderProjectionTab();
  renderActivityTab();
  updateConnectionUI();
  updateWorkbookInfo();
}

// ---------- Marriage split calculator ----------------------------------------
let marSplitRatio = 0.5; // Dheeraj's share of total (0..1); 0.5 = equal split

function updateMarriageSplitUI() {
  const amountEl = $('mar-amount');
  const dEl = $('mar-dheeraj-share');
  const lEl = $('mar-lasya-share');
  if (!amountEl || !dEl || !lEl) return;
  const amount = Math.max(0, Number(amountEl.value) || 0);
  const d = Math.max(0, Number(dEl.value) || 0);
  const l = Math.max(0, Number(lEl.value) || 0);
  const dPct = amount > 0 ? (d / amount) * 100 : marSplitRatio * 100;
  const lPct = amount > 0 ? (l / amount) * 100 : 100 - marSplitRatio * 100;
  const dPctEl = $('mar-dheeraj-pct');
  const lPctEl = $('mar-lasya-pct');
  const barD = $('mar-split-bar-d');
  const barL = $('mar-split-bar-l');
  const hint = $('mar-split-hint');
  if (dPctEl) dPctEl.textContent = `${dPct.toFixed(1)}%`;
  if (lPctEl) lPctEl.textContent = `${lPct.toFixed(1)}%`;
  if (barD) barD.style.width = `${Math.max(0, Math.min(100, dPct))}%`;
  if (barL) barL.style.width = `${Math.max(0, Math.min(100, lPct))}%`;
  if (hint) {
    hint.textContent = amount > 0
      ? `Total ${formatMoney(amount)} → Dheeraj ${formatMoney(d)} (${dPct.toFixed(1)}%) • Lasya ${formatMoney(l)} (${lPct.toFixed(1)}%)`
      : 'Enter the total amount above — the shares adjust automatically (Dheeraj ₹0 • Lasya ₹0).';
  }
}

function recalcMarriageSharesFromRatio() {
  const amountEl = $('mar-amount');
  const dEl = $('mar-dheeraj-share');
  const lEl = $('mar-lasya-share');
  if (!amountEl || !dEl || !lEl) return;
  const amount = Math.max(0, Number(amountEl.value) || 0);
  const d = round2(amount * marSplitRatio);
  const l = round2(amount - d);
  dEl.value = d;
  lEl.value = l;
  updateMarriageSplitUI();
}

function onMarriageAmountInput() {
  recalcMarriageSharesFromRatio();
}

function setMarriageSplit(dheerajPercent) {
  marSplitRatio = Math.max(0, Math.min(100, Number(dheerajPercent) || 0)) / 100;
  recalcMarriageSharesFromRatio();
}

function onMarriageShareInput(which) {
  const amountEl = $('mar-amount');
  const dEl = $('mar-dheeraj-share');
  const lEl = $('mar-lasya-share');
  if (!amountEl || !dEl || !lEl) return;
  const amount = Math.max(0, Number(amountEl.value) || 0);
  if (which === 'dheeraj') {
    let d = Number(dEl.value);
    if (!Number.isFinite(d) || d < 0) d = 0;
    if (d > amount) { d = amount; dEl.value = amount; }
    lEl.value = round2(amount - d);
    if (amount > 0) marSplitRatio = d / amount;
  } else {
    let l = Number(lEl.value);
    if (!Number.isFinite(l) || l < 0) l = 0;
    if (l > amount) { l = amount; lEl.value = amount; }
    dEl.value = round2(amount - l);
    if (amount > 0) marSplitRatio = (amount - l) / amount;
  }
  updateMarriageSplitUI();
}

// ---------- Loan payment preview --------------------------------------------
let paymentPrincipalTouched = false;

function onLoanPaymentAmountInput() {
  const amountEl = $('lpay-amount');
  const principalEl = $('lpay-principal');
  if (amountEl && principalEl && (!paymentPrincipalTouched || principalEl.value === '')) {
    principalEl.value = amountEl.value;
  }
  updateLoanPaymentPreview();
}

function onLoanPaymentPrincipalInput() {
  paymentPrincipalTouched = true;
  updateLoanPaymentPreview();
}

function updateLoanPaymentPreview() {
  const amountEl = $('lpay-amount');
  const principalEl = $('lpay-principal');
  const previewEl = $('lpay-interest-preview');
  const hintEl = $('lpay-outstanding-preview');
  const loanSel = $('lpay-loan');
  if (!amountEl || !principalEl || !previewEl || !hintEl || !loanSel) return;

  const amount = Math.max(0, Number(amountEl.value) || 0);
  let principal = principalEl.value === '' ? 0 : Number(principalEl.value);
  if (!Number.isFinite(principal) || principal < 0) principal = 0;
  if (principal > amount) principal = amount;
  const interest = round2(Math.max(0, amount - principal));
  previewEl.textContent = formatMoney(interest);

  const loan = loanById(loanSel.value);
  if (!loan) {
    hintEl.textContent = state.loans.length
      ? 'Select a loan to see how this payment changes its outstanding.'
      : 'Add a loan first, then log its payments here.';
    return;
  }
  const t = loanTotals(loan);
  const after = Math.max(0, round2(t.outstanding - principal));
  const what = loanDirectionLabel(loan.direction) === 'Given' ? 'receipt' : 'payment';
  hintEl.textContent = `${loan.name} • Outstanding ${formatINR(t.outstanding)} → after this ${what}: ${formatINR(after)}`;
}

// ---------- Entry editing ---------------------------------------------------
function ensureSelectOption(select, value, label = value) {
  if (!select || !value) return;
  if (![...select.options].some(o => o.value === value)) select.add(new Option(label, value));
  select.value = value;
}

function setFormEditState({ form, editing, titleId, submitId, cancelId, editTitle, addTitle, editLabel, addLabel }) {
  const title = $(titleId);
  const submit = $(submitId);
  const cancel = $(cancelId);
  if (title) title.textContent = editing ? editTitle : addTitle;
  if (submit) submit.textContent = editing ? editLabel : addLabel;
  if (cancel) cancel.classList.toggle('hidden', !editing);
  if (form) form.dataset.editing = editing ? 'true' : '';
}

function scrollFormIntoView(form) {
  if (!form) return;
  form.scrollIntoView({ behavior: 'smooth', block: 'start' });
  const first = form.querySelector('input:not([type="hidden"]), select, textarea');
  if (first) setTimeout(() => { try { first.focus({ preventScroll: true }); } catch { /* ignore */ } }, 50);
}

function startLoanEdit(id) {
  const loan = loanById(id);
  const form = $('form-loan');
  if (!loan || !form) return;
  if (state.editingLiabilityId) cancelLiabilityEdit();
  state.editingLoanId = loan.id;
  $('loan-name').value = loan.name || '';
  ensureSelectOption($('loan-direction'), loanDirectionLabel(loan.direction) === 'Given' ? 'Given' : 'Taken');
  $('loan-counterparty').value = loan.counterparty || '';
  ensureSelectOption($('loan-owner'), loan.owner);
  $('loan-principal').value = Number(loan.principal) || '';
  $('loan-rate').value = Number(loan.rate) || '';
  $('loan-emi').value = Number(loan.emi) || '';
  $('loan-start').value = loan.startDate || localDateStr();
  $('loan-tenure').value = Number(loan.tenure) || '';
  $('loan-notes').value = loan.notes || '';
  setFormEditState({
    form, editing: true, titleId: 'loan-form-title', submitId: 'loan-submit-btn', cancelId: 'loan-cancel-edit',
    editTitle: 'Edit Loan', addTitle: 'Track a Loan (Taken or Given)', editLabel: 'Save Changes', addLabel: '+ Add Loan'
  });
  scrollFormIntoView(form);
}

function cancelLoanEdit() {
  state.editingLoanId = null;
  const form = $('form-loan');
  if (form) form.reset();
  $('loan-start').value = localDateStr();
  setFormEditState({
    form, editing: false, titleId: 'loan-form-title', submitId: 'loan-submit-btn', cancelId: 'loan-cancel-edit',
    editTitle: 'Edit Loan', addTitle: 'Track a Loan (Taken or Given)', editLabel: 'Save Changes', addLabel: '+ Add Loan'
  });
}

// ---------- Loan payments: expand helpers, FY actions & edit -----------------
function toggleLoanExpand(id) {
  if (state.expandedLoans.has(id)) state.expandedLoans.delete(id);
  else state.expandedLoans.add(id);
  renderLoansTab();
}

function toggleLoanFyExpand(key) {
  if (state.expandedLoanFYs.has(key)) state.expandedLoanFYs.delete(key);
  else state.expandedLoanFYs.add(key);
  renderLoansTab();
}

// "Add" inside a financial-year block: pre-select the loan and default the
// date to the FY end (31 Mar) — change it for monthly payments.
function startLoanPaymentFor(loanId, fy) {
  if (state.editingLoanPaymentId) cancelLoanPaymentEdit();
  const sel = $('lpay-loan');
  if (sel && [...sel.options].some(o => o.value === loanId)) sel.value = loanId;
  const dateEl = $('lpay-date');
  if (dateEl && fy && fy !== '__none__') {
    const m = /^(\d{4})-(\d{2})$/.exec(fy);
    if (m) dateEl.value = `${2000 + Number(m[2])}-03-31`;
  }
  updateLoanPaymentPreview();
  scrollFormIntoView($('form-loan-payment'));
}

function loanPaymentById(id) { return (state.loanPayments || []).find(p => p.id === id) || null; }

function startLoanPaymentEdit(id) {
  const p = loanPaymentById(id);
  const form = $('form-loan-payment');
  if (!p || !form) return;
  if (state.editingLoanId) cancelLoanEdit();
  if (state.editingLiabilityId) cancelLiabilityEdit();
  if (state.editingInvestmentId) cancelInvestmentEdit();
  state.editingLoanPaymentId = p.id;
  $('lpay-date').value = p.date || localDateStr();
  const sel = $('lpay-loan');
  if (sel) ensureSelectOption(sel, p.loanId || p.loanName || '', p.loanName || p.loanId || '');
  $('lpay-amount').value = Number(p.amount) || '';
  $('lpay-principal').value = Number(p.principal) || '';
  ensureSelectOption($('lpay-mode'), p.mode || 'Other');
  $('lpay-notes').value = p.notes || '';
  paymentPrincipalTouched = true;
  setFormEditState({
    form, editing: true, titleId: 'lpay-form-title', submitId: 'lpay-submit-btn', cancelId: 'lpay-cancel-edit',
    editTitle: 'Edit Loan Payment', addTitle: 'Log Loan Payment / Repayment', editLabel: 'Save Changes', addLabel: '+ Add Payment'
  });
  updateLoanPaymentPreview();
  scrollFormIntoView(form);
}

function cancelLoanPaymentEdit() {
  state.editingLoanPaymentId = null;
  const form = $('form-loan-payment');
  if (form) form.reset();
  $('lpay-date').value = localDateStr();
  paymentPrincipalTouched = false;
  setFormEditState({
    form, editing: false, titleId: 'lpay-form-title', submitId: 'lpay-submit-btn', cancelId: 'lpay-cancel-edit',
    editTitle: 'Edit Loan Payment', addTitle: 'Log Loan Payment / Repayment', editLabel: 'Save Changes', addLabel: '+ Add Payment'
  });
  updateLoanPaymentPreview();
}

// Delete every payment belonging to one loan in one financial year.
function requestDeleteLoanFy(loanId, fy) {
  const loan = loanById(loanId);
  if (!loan) return;
  const targets = (state.loanPayments || []).filter(p =>
    paymentBelongsToLoan(p, loan) && (fyForDate(p.date) || '__none__') === fy);
  if (!targets.length) { showToast('No payments found in that financial year.', 'warning'); return; }
  const total = round2(targets.reduce((s, p) => s + (Number(p.amount) || 0), 0));
  state.pendingDelete = { kind: 'loanFy', loanId, fy, targets };
  const textEl = $('delete-modal-text');
  const noteEl = $('delete-modal-note');
  if (textEl) textEl.textContent = `This will remove all ${targets.length} payment${targets.length === 1 ? '' : 's'} (${formatINR(total)} total) for ${formatFY(fy)} on "${loan.name}".`;
  if (noteEl) noteEl.textContent = state.connected
    ? 'This update will be committed to the Excel workbook on GitHub and recorded in the Audit Log.'
    : 'Saving in this browser — the Excel on GitHub is not updated.';
  const modal = $('delete-modal');
  if (!modal) return;
  modal.classList.remove('hidden');
  modal.classList.add('flex');
}

function startLiabilityEdit(id) {
  const liability = liabilityById(id);
  const form = $('form-liability');
  if (!liability || !form) return;
  if (state.editingLoanId) cancelLoanEdit();
  state.editingLiabilityId = liability.id;
  $('lia-name').value = liability.name || '';
  ensureSelectOption($('lia-type'), liability.type || 'Debt');
  ensureSelectOption($('lia-owner'), liability.owner);
  $('lia-lender').value = liability.lender || '';
  $('lia-outstanding').value = Number(liability.outstanding) || '';
  $('lia-as-of').value = normalizeMonthValueSafe(liability.asOf) || localMonthStr();
  $('lia-notes').value = liability.notes || '';
  setFormEditState({
    form, editing: true, titleId: 'lia-form-title', submitId: 'lia-submit-btn', cancelId: 'lia-cancel-edit',
    editTitle: 'Edit Liability / Debt', addTitle: 'Add Liability / Debt', editLabel: 'Save Changes', addLabel: '+ Add Liability'
  });
  scrollFormIntoView(form);
}

function cancelLiabilityEdit() {
  state.editingLiabilityId = null;
  const form = $('form-liability');
  if (form) form.reset();
  $('lia-as-of').value = localMonthStr();
  setFormEditState({
    form, editing: false, titleId: 'lia-form-title', submitId: 'lia-submit-btn', cancelId: 'lia-cancel-edit',
    editTitle: 'Edit Liability / Debt', addTitle: 'Add Liability / Debt', editLabel: 'Save Changes', addLabel: '+ Add Liability'
  });
}

function investmentById(id) { return state.investments.find(r => r.id === id) || null; }

function startInvestmentEdit(id) {
  const inv = investmentById(id);
  const form = $('form-investment');
  if (!inv || !form) return;
  if (state.editingLoanId) cancelLoanEdit();
  if (state.editingLiabilityId) cancelLiabilityEdit();
  state.editingInvestmentId = inv.id;
  $('inv-date').value = inv.date || localDateStr();
  $('inv-asset').value = inv.asset || '';
  $('inv-platform').value = inv.platform || '';
  ensureSelectOption($('inv-owner'), inv.owner);
  ensureSelectOption($('inv-phase'), investmentPhase(inv));
  ensureSelectOption($('inv-category'), inv.category);
  ensureSelectOption($('inv-type'), inv.type || 'Buy');
  $('inv-invested').value = Number(inv.invested) || '';
  $('inv-current').value = Number(inv.current) || '';
  $('inv-notes').value = inv.notes || '';
  setFormEditState({
    form, editing: true, titleId: 'inv-form-title', submitId: 'inv-submit-btn', cancelId: 'inv-cancel-edit',
    editTitle: 'Edit Asset Holding', addTitle: 'Log Asset / Holding', editLabel: 'Save Changes', addLabel: '+ Add Asset'
  });
  scrollFormIntoView(form);
}

function cancelInvestmentEdit() {
  state.editingInvestmentId = null;
  const form = $('form-investment');
  if (form) form.reset();
  $('inv-date').value = localDateStr();
  setFormEditState({
    form, editing: false, titleId: 'inv-form-title', submitId: 'inv-submit-btn', cancelId: 'inv-cancel-edit',
    editTitle: 'Edit Asset Holding', addTitle: 'Log Asset / Holding', editLabel: 'Save Changes', addLabel: '+ Add Asset'
  });
}

function startInvestmentAdd({ phase = 'Post-Marriage', category = '', invType = '', asset = '', platform = '', owner = '' } = {}) {
  const form = $('form-investment');
  if (!form) return;
  if (state.editingLoanId) cancelLoanEdit();
  if (state.editingLiabilityId) cancelLiabilityEdit();
  if (state.editingInvestmentId) cancelInvestmentEdit();

  const chosenPhase = ASSET_PHASES.includes(phase) ? phase : 'Post-Marriage';
  const phaseEl = $('inv-phase');
  const categoryEl = $('inv-category');
  const ownerEl = $('inv-owner');
  const typeEl = $('inv-type');
  const presetOwner = owner || (ownerEl && ownerEl.value ? ownerEl.value : '');
  const currentCategory = categoryEl && categoryEl.value ? categoryEl.value : STOCK_PORTFOLIO_CATEGORY;

  form.reset();
  if (phaseEl) {
    ensureSelectOption(phaseEl, chosenPhase);
    phaseEl.value = chosenPhase;
  }
  if (categoryEl) {
    const chosenCategory = category || (chosenPhase === 'Real Estate' ? 'Real Estate' : currentCategory);
    ensureSelectOption(categoryEl, chosenCategory);
    categoryEl.value = chosenCategory;
  }
  $('inv-date').value = localDateStr();
  if (ownerEl && presetOwner) {
    if (owner && ![...ownerEl.options].some(o => o.value === owner)) ensureSelectOption(ownerEl, owner);
    if ([...ownerEl.options].some(o => o.value === presetOwner)) ownerEl.value = presetOwner;
  }
  if (typeEl) {
    const preferredType = invType || (chosenPhase === 'Real Estate'
      ? 'Buy'
      : (chosenPhase === 'Pre-Marriage' || category === 'PPF' || category === 'EPF'
        ? 'Existing Holding'
        : 'SIP'));
    ensureSelectOption(typeEl, preferredType);
    typeEl.value = preferredType;
  }
  if (asset) { const el = $('inv-asset'); if (el) el.value = asset; }
  if (platform) { const el = $('inv-platform'); if (el) el.value = platform; }
  setFormEditState({
    form, editing: false, titleId: 'inv-form-title', submitId: 'inv-submit-btn', cancelId: 'inv-cancel-edit',
    editTitle: 'Edit Asset Holding', addTitle: 'Log Asset / Holding', editLabel: 'Save Changes', addLabel: '+ Add Asset'
  });
  scrollFormIntoView(form);
}

// ---------- Operation helper & feedback -------------------------------------
let userMutatedLocal = false;

function commitOp(op, localLabel) {
  userMutatedLocal = true;
  const res = dispatchOp(op);
  if (!res || !res.applied) {
    if (res && res.reason === 'duplicate-entry') {
      showToast('That entry already exists.', 'warning');
    } else if (res && res.reason === 'not-found') {
      showToast('Entry was already removed.', 'warning');
    } else {
      showToast('Could not apply that change.', 'error');
    }
    return res;
  }
  if (state.connected) {
    showToast(`${localLabel} — saving to Excel on GitHub…`, 'success');
  } else if (state.localDiskSync) {
    showToast(`${localLabel} — saving to data/wealth-tracker.xlsx…`, 'success');
  } else {
    showToast(`${localLabel} (saved in this browser).`, 'success');
  }
  return res;
}

// ---------- Delete confirmation modal ---------------------------------------
function requestDelete(type, id) {
  const ledger = UI_TYPE_TO_LEDGER[type];
  if (!ledger || !id) return;
  const entry = (state[ledger] || []).find(r => r.id === id);
  if (!entry) return;
  state.pendingDelete = { type, ledger, id, entry };

  const textEl = $('delete-modal-text');
  const noteEl = $('delete-modal-note');
  if (textEl) textEl.textContent = `This will remove ${summarizeEntry(ledger, entry)}.`;

  let note = state.connected
    ? 'This update will be committed to the Excel workbook on GitHub and recorded in the Audit Log.'
    : state.localDiskSync
      ? 'This update will be saved directly to data/wealth-tracker.xlsx and recorded in the Audit Log.'
      : 'Saving in this browser — data/wealth-tracker.xlsx is not updated. Use Connect GitHub for automatic commits.';
  if (ledger === 'loans') {
    const linked = (state.loanPayments || []).filter(p => paymentBelongsToLoan(p, entry)).length;
    if (linked > 0) {
      note = `Also removes ${linked} linked loan payment${linked === 1 ? '' : 's'}. ` + note;
    }
  } else if (ledger === 'liabilities') {
    const linked = (state.liabilityPayments || []).filter(p => paymentBelongsToLiability(p, entry)).length;
    if (linked > 0) {
      note = `Also removes ${linked} linked FY repayment summar${linked === 1 ? 'y' : 'ies'}. ` + note;
    }
  }
  if (noteEl) noteEl.textContent = note;

  const modal = $('delete-modal');
  if (!modal) return;
  modal.classList.remove('hidden');
  modal.classList.add('flex');
  const confirmBtn = $('btn-confirm-delete');
  if (confirmBtn) setTimeout(() => { try { confirmBtn.focus(); } catch { /* ignore */ } }, 20);
}

function closeDeleteModal() {
  state.pendingDelete = null;
  const modal = $('delete-modal');
  if (!modal) return;
  modal.classList.add('hidden');
  modal.classList.remove('flex');
}

function confirmDelete() {
  const pending = state.pendingDelete;
  if (!pending) return;
  if (pending.kind === 'loanFy') {
    const targets = pending.targets || [];
    closeDeleteModal();
    let applied = 0;
    targets.forEach(t => {
      const res = commitOp(createOp('delete', { ledger: 'loanPayments', targetId: t.id, entry: t }), 'Loan payment deleted');
      if (res && res.applied) applied++;
    });
    if (applied) showToast(`Deleted ${applied} payment${applied === 1 ? '' : 's'} for ${formatFY(pending.fy)}.`, 'success');
    return;
  }
  if (pending.kind === 'planNode') {
    const { planId, index, plan } = pending;
    closeDeleteModal();
    const fresh = planById(planId) || plan;
    if (!fresh) return;
    const nodes = planNodesSeed(fresh);
    if (index < 0 || index >= nodes.length) return;
    nodes.splice(index, 1);
    const res = planGoalCommit(fresh, nodes);
    if (res && res.applied) {
      state.editingPlanNode = null;
      renderFuturePlansTab();
    }
    return;
  }
  const cfg = LEDGER_CONFIG[pending.ledger];
  const label = cfg ? `Deleted ${cfg.singular}` : 'Entry deleted';
  closeDeleteModal();
  const res = commitOp(createOp('delete', {
    ledger: pending.ledger,
    targetId: pending.id,
    entry: pending.entry
  }), label);
  if (res && res.applied) {
    if (pending.ledger === 'loans' && state.editingLoanId === pending.id) cancelLoanEdit();
    if (pending.ledger === 'liabilities' && state.editingLiabilityId === pending.id) cancelLiabilityEdit();
    if (pending.ledger === 'investments' && state.editingInvestmentId === pending.id) cancelInvestmentEdit();
  }
}

// ---------- Categories & Lists management -----------------------------------
function addListItem(form, key) {
  if (!LIST_KEYS.includes(key)) return;
  const input = form.querySelector('input');
  const val = input ? input.value.trim() : '';
  if (!val) return;
  const current = Array.isArray(state.lists[key]) ? state.lists[key] : [];
  if (current.includes(val)) {
    showToast(`"${val}" is already in this list.`, 'warning');
    return;
  }
  const next = { ...state.lists, [key]: [...current, val] };
  if (input) input.value = '';
  commitOp(createOp('setLists', { lists: next }), `Added "${val}" to list`);
}

function removeListItem(key, idx) {
  if (!LIST_KEYS.includes(key)) return;
  const current = Array.isArray(state.lists[key]) ? state.lists[key] : [];
  if (current.length <= 1) {
    showToast('Keep at least one item in each list.', 'warning');
    return;
  }
  if (idx < 0 || idx >= current.length) return;
  const removed = current[idx];
  const nextItems = current.filter((_, i) => i !== idx);
  const next = { ...state.lists, [key]: nextItems };
  commitOp(createOp('setLists', { lists: next }), `Removed "${removed}"`);
}

function resetListsToDefaults() {
  const next = normalizeLists(DEFAULT_LISTS, DEFAULT_LISTS);
  commitOp(createOp('setLists', { lists: next }), 'Dropdown lists reset to defaults');
}

// ---------- Excel Download & Import -----------------------------------------
async function handleDownloadExcel() {
  const btn = $('btn-download-excel');
  const originalLabel = btn ? btn.textContent : '';
  if (btn) { btn.disabled = true; btn.textContent = 'Generating…'; }
  try {
    // Exports decoded/plaintext values plus Audit Log and Access Log tabs.
    const buffer = await buildWorkbookBuffer(EXCELJS(), state.work, {
      generatedAt: new Date().toISOString(),
      encrypted: false
    });
    const blob = new Blob([buffer], { type: EXCEL_MIME });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'wealth-tracker.xlsx';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast('Downloaded decoded wealth-tracker.xlsx with live Dashboard formulas, Audit Log and Access Log.', 'success');
  } catch (err) {
    showToast(`Could not generate Excel file: ${(err && err.message) || 'unknown error'}`, 'error');
  } finally {
    if (btn) { btn.disabled = false; btn.textContent = originalLabel; }
  }
}

async function handleImportExcel(file) {
  if (!file) return;
  if (!/\.xlsx$/i.test(file.name || '')) {
    showToast('Please select a valid .xlsx Excel workbook.', 'error');
    return;
  }
  const btn = $('btn-import-excel');
  const originalLabel = btn ? btn.textContent : '';
  if (btn) { btn.disabled = true; btn.textContent = 'Importing…'; }
  try {
    const bytes = new Uint8Array(await file.arrayBuffer());
    const parsed = await parseWorkbook(EXCELJS(), bytes);
    const data = buildImportData(parsed, state.work);
    const sheetsSummary = parsed.presentSheets.join(', ');
    commitOp(createOp('import', { data }), `Imported ${file.name} (${sheetsSummary})`);
  } catch (err) {
    const message = err instanceof InvalidWorkbookError
      ? err.message
      : `Could not import "${file.name}": ${(err && err.message) || 'parse error'}`;
    showToast(message, 'error');
  } finally {
    if (btn) { btn.disabled = false; btn.textContent = originalLabel; }
    const input = $('import-file-input');
    if (input) input.value = '';
  }
}

// ---------- Form submit handlers --------------------------------------------
function bindFormHandlers() {
  const formIncome = $('form-income');
  if (formIncome) {
    formIncome.addEventListener('submit', (e) => {
      e.preventDefault();
      const amount = Number($('inc-amount').value);
      if (!(amount > 0)) { showToast('Enter a positive income amount.', 'error'); return; }
      const entry = {
        date: $('inc-date').value,
        owner: $('inc-owner').value,
        source: $('inc-source').value,
        description: $('inc-desc').value.trim(),
        amount,
        notes: $('inc-notes').value.trim()
      };
      const res = commitOp(createOp('add', { ledger: 'income', entry }), 'Income entry added');
      if (res && res.applied) {
        formIncome.reset();
        $('inc-date').value = localDateStr();
      }
    });
  }

  const formExpense = $('form-expense');
  if (formExpense) {
    formExpense.addEventListener('submit', (e) => {
      e.preventDefault();
      const amount = Number($('exp-amount').value);
      if (!(amount > 0)) { showToast('Enter a positive expense amount.', 'error'); return; }
      const entry = {
        date: $('exp-date').value,
        tier: $('exp-tier').value,
        category: $('exp-category').value,
        item: $('exp-item').value.trim(),
        owner: $('exp-owner').value,
        amount,
        mode: $('exp-mode').value,
        notes: $('exp-notes').value.trim()
      };
      const res = commitOp(createOp('add', { ledger: 'expenses', entry }), 'Expense added');
      if (res && res.applied) {
        formExpense.reset();
        $('exp-date').value = localDateStr();
      }
    });
  }

  const formMarriage = $('form-marriage');
  if (formMarriage) {
    formMarriage.addEventListener('submit', (e) => {
      e.preventDefault();
      const amount = Number($('mar-amount').value);
      if (!(amount > 0)) { showToast('Enter a positive marriage expense amount.', 'error'); return; }
      let dheerajShare = round2($('mar-dheeraj-share').value);
      let lasyaShare = round2($('mar-lasya-share').value);
      if (dheerajShare < 0) dheerajShare = 0;
      if (lasyaShare < 0) lasyaShare = 0;
      if (Math.abs((dheerajShare + lasyaShare) - amount) > 0.009) {
        dheerajShare = round2(amount * marSplitRatio);
        lasyaShare = round2(amount - dheerajShare);
      }
      const entry = {
        date: $('mar-date').value,
        whoseExpense: $('mar-side').value,
        event: $('mar-event').value,
        type: $('mar-type').value,
        description: $('mar-desc').value.trim(),
        paidBy: $('mar-paid-by').value,
        amount,
        dheerajShare,
        lasyaShare,
        notes: $('mar-notes').value.trim()
      };
      const res = commitOp(createOp('add', { ledger: 'marriageExpenses', entry }), 'Marriage expense added');
      if (res && res.applied) {
        formMarriage.reset();
        $('mar-date').value = localDateStr();
        marSplitRatio = 0.5;
        recalcMarriageSharesFromRatio();
      }
    });
  }

  const formPlan = $('form-plan');
  if (formPlan) {
    formPlan.addEventListener('submit', (e) => {
      e.preventDefault();
      const name = ($('plan-name').value || '').trim();
      if (!name) { showToast('Enter a name for the plan.', 'error'); return; }
      const budget = Number($('plan-budget').value) || 0;
      if (budget < 0) { showToast('Budget cannot be negative.', 'error'); return; }
      const editingId = state.editingPlanId;
      const existing = editingId ? planById(editingId) : null;
      const monthlySavings = Number($('plan-monthly').value) || 0;
      const savingsStart = ($('plan-savings-start').value || '').slice(0, 7);
      const entry = {
        id: editingId || undefined,
        name,
        owner: $('plan-owner').value,
        budget,
        saved: existing ? planSavedTotal(existing) : 0,
        targetDate: $('plan-target').value || '',
        savings: existing ? (existing.savings || '') : '',
        monthlySavings,
        savingsStart,
        notes: $('plan-notes').value.trim()
      };
      const opPayload = editingId
        ? { ledger: 'futurePlans', targetId: editingId, entry }
        : { ledger: 'futurePlans', entry };
      const res = commitOp(createOp(editingId ? 'update' : 'add', opPayload), editingId ? 'Plan updated' : 'Future plan added');
      if (res && res.applied) {
        resetPlanForm();
        renderFuturePlansTab();
      }
    });
    ['plan-budget', 'plan-monthly', 'plan-savings-start', 'plan-target'].forEach(id => {
      const el = $(id);
      if (el) el.addEventListener('input', updatePlanTargetSuggestion);
    });
  }

  const formInvestment = $('form-investment');
  if (formInvestment) {
    formInvestment.addEventListener('submit', (e) => {
      e.preventDefault();
      const phaseEl = $('inv-phase');
      const ownerEl = $('inv-owner');
      const chosenPhase = ASSET_PHASES.includes(phaseEl.value) ? phaseEl.value : 'Post-Marriage';
      const chosenOwner = ownerEl.value;
      const invested = Number($('inv-invested').value);
      const current = Number($('inv-current').value);
      if (!Number.isFinite(invested) || invested < 0 || !Number.isFinite(current) || current < 0) {
        showToast('Enter valid non-negative invested and current values.', 'error');
        return;
      }
      const editingId = state.editingInvestmentId;
      const entry = {
        id: editingId || undefined,
        date: $('inv-date').value,
        asset: $('inv-asset').value.trim(),
        platform: $('inv-platform').value.trim(),
        owner: chosenOwner,
        category: $('inv-category').value,
        type: $('inv-type').value,
        phase: chosenPhase,
        invested,
        current,
        notes: $('inv-notes').value.trim()
      };
      const opPayload = editingId
        ? { ledger: 'investments', targetId: editingId, entry }
        : { ledger: 'investments', entry };
      const res = commitOp(createOp(editingId ? 'update' : 'add', opPayload), editingId ? 'Asset updated' : 'Asset added');
      if (res && res.applied) {
        // Reveal the phase/category where the asset now lives so the user sees the saved row.
        state.expandedPortfolios.add(phaseExpandKey(chosenPhase));
        state.expandedPortfolios.add(categoryExpandKey(chosenPhase, entry.category));
        if (editingId) {
          cancelInvestmentEdit();
        } else {
          formInvestment.reset();
          $('inv-date').value = localDateStr();
          // Keep Phase + Category + Owner for quick bulk entry in the same bucket.
          phaseEl.value = chosenPhase;
          const catEl = $('inv-category');
          if (catEl) {
            ensureSelectOption(catEl, entry.category);
            catEl.value = entry.category;
          }
          const typeEl = $('inv-type');
          if (typeEl && entry.type) typeEl.value = entry.type;
          if (ownerEl && [...ownerEl.options].some(o => o.value === chosenOwner)) ownerEl.value = chosenOwner;
        }
        renderInvestmentsTab();
      }
    });
  }

  const formLoan = $('form-loan');
  if (formLoan) {
    formLoan.addEventListener('submit', (e) => {
      e.preventDefault();
      const principal = Number($('loan-principal').value);
      if (!(principal > 0)) { showToast('Enter a positive loan principal amount.', 'error'); return; }
      const editingId = state.editingLoanId;
      const entry = {
        id: editingId || makeId('loan'),
        name: $('loan-name').value.trim(),
        direction: $('loan-direction').value,
        counterparty: $('loan-counterparty').value.trim(),
        owner: $('loan-owner').value,
        principal,
        rate: Number($('loan-rate').value) || 0,
        emi: Number($('loan-emi').value) || 0,
        startDate: $('loan-start').value,
        tenure: Number($('loan-tenure').value) || 0,
        notes: $('loan-notes').value.trim()
      };
      const opPayload = editingId
        ? { ledger: 'loans', targetId: editingId, entry }
        : { ledger: 'loans', entry };
      const res = commitOp(createOp(editingId ? 'update' : 'add', opPayload), editingId ? 'Loan updated' : 'Loan added');
      if (res && res.applied) {
        if (editingId) {
          cancelLoanEdit();
        } else {
          formLoan.reset();
          $('loan-start').value = localDateStr();
          const payLoanSel = $('lpay-loan');
          if (payLoanSel && res.entry) {
            payLoanSel.value = res.entry.id;
            updateLoanPaymentPreview();
          }
        }
      }
    });
  }

  const formLoanPayment = $('form-loan-payment');
  if (formLoanPayment) {
    formLoanPayment.addEventListener('submit', (e) => {
      e.preventDefault();
      const loan = loanById($('lpay-loan').value);
      if (!loan) { showToast('Add a loan first, then select it to log a payment.', 'warning'); return; }
      const amount = Number($('lpay-amount').value);
      if (!(amount > 0)) { showToast('Enter a positive payment amount.', 'error'); return; }
      const pRaw = $('lpay-principal').value;
      let principal = pRaw === '' ? amount : Number(pRaw);
      if (!Number.isFinite(principal) || principal < 0) principal = 0;
      if (principal > amount) {
        showToast('Principal portion cannot exceed total payment amount — capped to total amount.', 'warning');
        principal = amount;
      }
      principal = round2(principal);
      const interest = round2(Math.max(0, amount - principal));
      const editingId = state.editingLoanPaymentId;
      const entry = {
        id: editingId || undefined,
        date: $('lpay-date').value,
        loanId: loan.id,
        loanName: loan.name,
        amount: round2(amount),
        principal,
        interest,
        mode: $('lpay-mode').value,
        paidBy: round2(amount) >= 50000 ? 'Dheeraj Parents' : 'Dheeraj',
        notes: $('lpay-notes').value.trim()
      };
      const res = editingId
        ? commitOp(createOp('update', { ledger: 'loanPayments', targetId: editingId, entry }), 'Loan payment updated')
        : commitOp(createOp('add', { ledger: 'loanPayments', entry }), 'Loan payment logged');
      if (res && res.applied) {
        const selectedLoanId = loan.id;
        if (editingId) cancelLoanPaymentEdit();
        else {
          formLoanPayment.reset();
          $('lpay-date').value = localDateStr();
          paymentPrincipalTouched = false;
        }
        const payLoanSel = $('lpay-loan');
        if (payLoanSel && [...payLoanSel.options].some(o => o.value === selectedLoanId)) payLoanSel.value = selectedLoanId;
        updateLoanPaymentPreview();
      }
    });
  }

  const formLiability = $('form-liability');
  if (formLiability) {
    formLiability.addEventListener('submit', (e) => {
      e.preventDefault();
      const outstanding = Number($('lia-outstanding').value);
      if (!Number.isFinite(outstanding) || outstanding < 0) {
        showToast('Enter a valid non-negative outstanding balance.', 'error');
        return;
      }
      const editingId = state.editingLiabilityId;
      const entry = {
        id: editingId || makeId('lia'),
        name: $('lia-name').value.trim(),
        type: $('lia-type').value,
        lender: $('lia-lender').value.trim(),
        owner: $('lia-owner').value,
        outstanding: round2(outstanding),
        asOf: $('lia-as-of').value,
        notes: $('lia-notes').value.trim()
      };
      const opPayload = editingId
        ? { ledger: 'liabilities', targetId: editingId, entry }
        : { ledger: 'liabilities', entry };
      const res = commitOp(createOp(editingId ? 'update' : 'add', opPayload), editingId ? 'Liability updated' : 'Liability added');
      if (res && res.applied) {
        if (editingId) {
          cancelLiabilityEdit();
        } else {
          formLiability.reset();
          $('lia-as-of').value = localMonthStr();
          const liaSel = $('lia-pay-liability');
          if (liaSel && res.entry) liaSel.value = res.entry.id;
        }
      }
    });
  }

  const formLiabilityPayment = $('form-liability-payment');
  if (formLiabilityPayment) {
    formLiabilityPayment.addEventListener('submit', (e) => {
      e.preventDefault();
      const liability = liabilityById($('lia-pay-liability').value);
      if (!liability) { showToast('Add a liability first, then select it to log an FY summary.', 'warning'); return; }
      const fy = parseFYInput($('lia-pay-fy').value);
      if (!fy) { showToast('Enter a valid fiscal year like 2026-27 (Apr–Mar).', 'error'); return; }
      const principal = round2(Number($('lia-pay-principal').value));
      const interest = round2(Number($('lia-pay-interest').value));
      if (!Number.isFinite(principal) || principal < 0 || !Number.isFinite(interest) || interest < 0) {
        showToast('Principal and interest components must be non-negative numbers.', 'error');
        return;
      }
      const entry = {
        id: makeId('lpay'),
        liabilityId: liability.id,
        liabilityName: liability.name,
        fy,
        principal,
        interest,
        notes: $('lia-pay-notes').value.trim()
      };
      const res = commitOp(createOp('add', { ledger: 'liabilityPayments', entry }), `FY ${fy} repayment summary added`);
      if (res && res.applied) {
        const selectedLiaId = liability.id;
        formLiabilityPayment.reset();
        $('lia-pay-fy').value = currentFY();
        const liaSel = $('lia-pay-liability');
        if (liaSel && [...liaSel.options].some(o => o.value === selectedLiaId)) liaSel.value = selectedLiaId;
        updateLiabilityPaymentPreview();
      }
    });
  }
}

// ---------- Event wiring ----------------------------------------------------
function bindEvents() {
  // Delegated click handlers
  document.addEventListener('click', (e) => {
    const tabBtn = e.target.closest('[data-tab]');
    if (tabBtn && tabBtn.dataset.tab) {
      switchTab(tabBtn.dataset.tab);
      return;
    }
    const actionEl = e.target.closest('[data-action]');
    if (!actionEl) return;
    const action = actionEl.dataset.action;
    if (action === 'open-setup') {
      e.preventDefault();
      openSetupModal();
    } else if (action === 'close-setup') {
      closeSetupModal();
    } else if (action === 'close-delete') {
      closeDeleteModal();
    } else if (action === 'mar-split') {
      setMarriageSplit(actionEl.dataset.percent);
    } else if (action === 'toggle-portfolio') {
      togglePortfolio(actionEl.dataset.key);
    } else if (action === 'add-investment') {
      startInvestmentAdd({ phase: actionEl.dataset.phase, category: actionEl.dataset.category || '', invType: actionEl.dataset.invtype || '', asset: actionEl.dataset.asset || '', platform: actionEl.dataset.platform || '', owner: actionEl.dataset.owner || '' });
    } else if (action === 'toggle-loan') {
      toggleLoanExpand(actionEl.dataset.id);
    } else if (action === 'toggle-loan-fy') {
      toggleLoanFyExpand(actionEl.dataset.key);
    } else if (action === 'lpay-add') {
      startLoanPaymentFor(actionEl.dataset.loan, actionEl.dataset.fy);
    } else if (action === 'lpay-fy-delete') {
      requestDeleteLoanFy(actionEl.dataset.loan, actionEl.dataset.fy);
    } else if (action === 'plan-node-add') {
      addPlanNode(actionEl.dataset.plan, actionEl);
    } else if (action === 'plan-node-edit') {
      state.editingPlanNode = { planId: actionEl.dataset.plan, index: Number(actionEl.dataset.index) };
      renderFuturePlansTab();
    } else if (action === 'plan-node-save') {
      savePlanNodeEdit(actionEl.dataset.plan, Number(actionEl.dataset.index), actionEl);
    } else if (action === 'plan-node-cancel') {
      state.editingPlanNode = null;
      renderFuturePlansTab();
    } else if (action === 'plan-node-delete') {
      requestDeletePlanNode(actionEl.dataset.plan, Number(actionEl.dataset.index));
    } else if (action === 'proj-month-add') {
      addProjMonth();
    } else if (action === 'proj-month-save') {
      const m = actionEl.dataset.month;
      const panel = m && document.querySelector(`tr.proj-month-panel[data-month="${m}"]`);
      if (m) saveProjMonth(m, panel);
    } else if (action === 'proj-month-cancel') {
      if (actionEl.dataset.month) cancelProjMonth(actionEl.dataset.month);
    } else if (action === 'edit') {
      if (actionEl.dataset.type === 'loan') startLoanEdit(actionEl.dataset.id);
      else if (actionEl.dataset.type === 'liability') startLiabilityEdit(actionEl.dataset.id);
      else if (actionEl.dataset.type === 'investment') startInvestmentEdit(actionEl.dataset.id);
      else if (actionEl.dataset.type === 'loanPayment') startLoanPaymentEdit(actionEl.dataset.id);
      else if (actionEl.dataset.type === 'futurePlan') startPlanEdit(actionEl.dataset.id);
    } else if (action === 'delete') {
      requestDelete(actionEl.dataset.type, actionEl.dataset.id);
    } else if (action === 'remove-list-item') {
      removeListItem(actionEl.dataset.key, Number(actionEl.dataset.index));
    }
  });

  // Delegated list-add form submissions (Categories & Lists tab)
  document.addEventListener('submit', (e) => {
    const form = e.target.closest('form[data-list-form]');
    if (!form) return;
    e.preventDefault();
    addListItem(form, form.dataset.listForm);
  });

  // Modal backdrop click & Escape key
  const setupModal = $('setup-modal');
  if (setupModal) setupModal.addEventListener('click', (e) => { if (e.target === setupModal) closeSetupModal(); });
  const deleteModal = $('delete-modal');
  if (deleteModal) deleteModal.addEventListener('click', (e) => { if (e.target === deleteModal) closeDeleteModal(); });
  document.addEventListener('keydown', (e) => {
    if (e.key !== 'Escape') return;
    if (deleteModal && !deleteModal.classList.contains('hidden')) closeDeleteModal();
    else if (setupModal && !setupModal.classList.contains('hidden')) closeSetupModal();
  });

  // Header & modal buttons
  const on = (id, ev, fn) => { const el = $(id); if (el) el.addEventListener(ev, fn); };
  on('btn-sync-now', 'click', handleSyncNow);
  on('btn-banner-connect', 'click', openSetupModal);
  on('btn-banner-setup', 'click', openSetupModal);
  on('btn-banner-create', 'click', () => handleCreateWorkbook({ fromBanner: true, trigger: $('btn-banner-create') }));
  on('btn-toggle-token', 'click', toggleTokenVisibility);
  on('gate-key-form', 'submit', handleGateUnlock);
  on('btn-gate-github', 'click', openSetupModal);
  on('btn-lock', 'click', handleLock);
  on('btn-connect', 'click', handleConnect);
  on('btn-disconnect', 'click', handleDisconnect);
  on('btn-create-workbook', 'click', () => handleCreateWorkbook({ fromBanner: false, trigger: $('btn-create-workbook') }));
  on('btn-confirm-delete', 'click', confirmDelete);
  on('btn-reset-lists', 'click', resetListsToDefaults);
  on('loan-cancel-edit', 'click', cancelLoanEdit);
  on('lia-cancel-edit', 'click', cancelLiabilityEdit);
  on('plan-cancel-edit', 'click', cancelPlanEdit);
  on('inv-cancel-edit', 'click', cancelInvestmentEdit);
  on('lpay-cancel-edit', 'click', cancelLoanPaymentEdit);
  on('identity-mode-select', 'change', updateIdentityPreview);

  // Workbook download & import
  on('btn-download-excel', 'click', handleDownloadExcel);
  on('btn-import-excel', 'click', () => { const inp = $('import-file-input'); if (inp) inp.click(); });
  on('import-file-input', 'change', (e) => {
    const file = e.target && e.target.files && e.target.files[0];
    if (file) handleImportExcel(file);
  });

  // Dynamic form helpers
  on('mar-amount', 'input', onMarriageAmountInput);
  on('mar-dheeraj-share', 'input', () => onMarriageShareInput('dheeraj'));
  on('mar-lasya-share', 'input', () => onMarriageShareInput('lasya'));
  on('inv-phase', 'change', onInvestmentPhaseChange);
  on('lpay-amount', 'input', onLoanPaymentAmountInput);
  on('lpay-principal', 'input', onLoanPaymentPrincipalInput);
  on('lpay-loan', 'change', updateLoanPaymentPreview);
  on('lia-pay-principal', 'input', updateLiabilityPaymentPreview);
  on('lia-pay-interest', 'input', updateLiabilityPaymentPreview);

  // Search & filter listeners
  for (const id of ['inc-search', 'inc-filter-owner', 'inc-filter-source', 'inc-filter-month']) {
    on(id, id.includes('search') ? 'input' : 'change', renderIncomeTab);
  }
  for (const id of ['exp-search', 'exp-filter-tier', 'exp-filter-category', 'exp-filter-owner', 'exp-filter-month']) {
    on(id, id.includes('search') ? 'input' : 'change', renderExpensesTab);
  }
  for (const id of ['mar-search', 'mar-filter-side', 'mar-filter-event', 'mar-filter-type', 'mar-filter-payer', 'mar-filter-month']) {
    on(id, id.includes('search') ? 'input' : 'change', renderMarriageTab);
  }
  on('inv-search', 'input', onInvestmentSearchInput);
  for (const id of ['inv-filter-phase', 'inv-filter-owner', 'inv-filter-category', 'inv-filter-month']) {
    on(id, 'change', renderInvestmentsTab);
  }
  for (const id of ['loan-search', 'loan-filter-direction', 'lpay-search', 'lpay-filter-loan', 'lpay-filter-month']) {
    on(id, id.includes('search') ? 'input' : 'change', renderLoansTab);
  }
  for (const id of ['lia-search', 'lia-pay-search', 'lia-pay-filter-liability']) {
    on(id, id.includes('search') ? 'input' : 'change', renderLiabilitiesTab);
  }
  for (const id of ['plan-search', 'plan-filter-owner']) {
    on(id, id.includes('search') ? 'input' : 'change', renderFuturePlansTab);
  }
  for (const id of ['fire-expense', 'fire-inflation', 'fire-retire-year', 'fire-end-year', 'fire-other-income', 'fire-pre-ret', 'fire-post-ret']) {
    on(id, 'input', renderFireTab);
  }
  on('btn-fire-save', 'click', saveFirePlan);
  bindCorpusIqEvents();
  for (const id of ['audit-search', 'audit-filter-action', 'access-search', 'access-filter-status']) {
    on(id, id.includes('search') ? 'input' : 'change', renderActivityTab);
  }

  // Ledger / write forms
  bindFormHandlers();

  // Lifecycle listeners
  window.addEventListener('pagehide', onPageHide);
  window.addEventListener('pageshow', onPageShow);
  document.addEventListener('visibilitychange', onVisibilityChange);
  window.addEventListener('online', onOnline);
  window.addEventListener('offline', onOffline);
}

// ---------- Theme (dark mode) ---------------------------------------------------
function isDarkTheme() {
  return typeof document !== 'undefined' && document.documentElement.classList.contains('dark');
}

function chartGridColor() {
  return isDarkTheme() ? '#334155' : '#f1f5f9';
}

function applyChartTheme() {
  if (typeof globalThis.Chart === 'undefined' || !globalThis.Chart.defaults) return;
  globalThis.Chart.defaults.color = isDarkTheme() ? '#94a3b8' : '#666';
  globalThis.Chart.defaults.borderColor = isDarkTheme() ? '#1e293b' : '#e5e7eb';
}

function onThemeChange() {
  applyChartTheme();
  refreshAll();
}

// ---------- Startup ---------------------------------------------------------
async function init() {
  removeKey(STORAGE_KEYS.accessGrant); // legacy persisted grants no longer unlock on reload
  fillTodayInputs();
  bindEvents();
  recalcMarriageSharesFromRatio();
  sweepLocalSessions();
  await loadServerConfigAndConnect();
  updateAuthGateUI();

  if (state.authorized) {
    setGateStatus('');
    startLocalHeartbeat();
  } else {
    setGateStatus('Enter your access key to unlock the tracker.', 'info');
  }
  applyChartTheme();
  document.addEventListener('wt:themechange', onThemeChange);
  refreshAll();

  if (state.connected) {
    if (state.authorized) {
      startHeartbeat();
      requestSync('load', { quiet: true }).then((res) => {
        if (res && res.ok && state.authorized) {
          setGateStatus('');
          updateAuthGateUI();
          refreshAll();
        } else if (res && !res.unauthorized && !state.authorized) {
          setGateStatus((res && res.message) || 'Could not verify access. Please unlock again.', 'error');
        }
      });
    } else if (state.envManagedGitHub || state.runtimeManagedGitHub) {
      setGateStatus('Unlock with your access key to load the shared workbook.', 'info');
    } else {
      setGateStatus('A GitHub token is saved on this device — unlock with your access key to start syncing.', 'info');
    }
  } else if (state.authorized) {
    tryAutoLoadSiteWorkbook({ quiet: true });
  }
}

if (document.readyState === 'loading') {
  document.addEventListener('DOMContentLoaded', init);
} else {
  init();
}



