// ---------------------------------------------------------------------------
// Central configuration for Dheeraj & Lasya Wealth Tracker (CorpusIQ) v2
// Shared by the browser app, the Node build script and the test-suite.
// ---------------------------------------------------------------------------

export const APP_VERSION = '2.0.0';
export const APP_TITLE = 'Dheeraj & Lasya Wealth Tracker';
export const SCHEMA_VERSION = 2;

// --- GitHub / workbook defaults --------------------------------------------
export const GITHUB_API_BASE = 'https://api.github.com';
export const GITHUB_API_VERSION = '2022-11-28';
export const DEFAULT_BRANCH = 'main';
export const DEFAULT_WORKBOOK_PATH = 'data/wealth-tracker.xlsx';
export const EXCEL_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
export const MAX_WORKBOOK_BYTES = 25 * 1024 * 1024; // GitHub Contents API hard limit is 100 MB, keep sane.
export const REMOTE_RETRY_LIMIT = 4;

// --- Timing ----------------------------------------------------------------
// Access Log heartbeats update the Access Log sheet at most every 5 minutes
// (each update is a workbook commit, so this keeps commit noise low).
export const ACCESS_HEARTBEAT_MS = 5 * 60 * 1000;
// A session whose heartbeat is older than this is treated as abandoned (closed tab).
export const STALE_SESSION_MS = 15 * 60 * 1000;

// --- Browser storage keys ---------------------------------------------------
export const STORAGE_KEYS = {
  config: 'wt2_config_v1',
  token: 'wt2_token_v1',
  work: 'wt2_work_v1',
  pendingOps: 'wt2_pending_ops_v1',
  pendingFinalizes: 'wt2_pending_finalizes_v1',
  legacyMigrated: 'wt2_legacy_migrated_v1',
  accessGrant: 'wt2_access_grant_v1',
  accessSessions: 'wt2_access_sessions_v1',
  firePlan: 'wt2_fire_plan_v1',
  corpusiq: 'wt2_corpusiq_v1'
};
export const LEGACY_STORAGE_KEYS = {
  data: 'dl_wealth_data_v1',
  lists: 'dl_wealth_custom_lists_v1',
  oldListsMigrated: 'dl_wealth_lists_migrated_v7'
};

// --- Personal access keys -----------------------------------------------------
// The gate asks for one of these keys; no GitHub account or email address is
// required to view the tracker. Only SHA-256 hashes are shipped in the bundle —
// the raw keys are shared privately. Keys are matched case-insensitively.
export const ACCESS_KEY_USERS = Object.freeze([
  { name: 'Dheeraj', keyHash: 'f630c776351910d62864904aaf797bef3b7c1c49b8e5309f3a509f1ddcf61cd7' },
  { name: 'Lasya', keyHash: '3f0fef075f491a54f3d11d5d8a7ace0ad4770d09bcc879d4807f59d5bc91f5f4' },
  // Admin key unlocks the hidden Activity & Access tab (Audit Log + Access Log).
  { name: 'Admin', keyHash: '37f9080c2e0f7e43bccb1001ad2b6da094c5d77eaa4c12da2df39743f7ecbe41', admin: true }
]);

export async function sha256Hex(text) {
  const subtle = globalThis.crypto && globalThis.crypto.subtle;
  if (!subtle || typeof subtle.digest !== 'function') return '';
  const buf = await subtle.digest('SHA-256', new TextEncoder().encode(String(text)));
  return Array.from(new Uint8Array(buf), b => b.toString(16).padStart(2, '0')).join('');
}

// Returns { name } for a valid access key, otherwise null.
export async function identifyAccessKey(raw) {
  const key = String(raw == null ? '' : raw).trim().toLowerCase();
  if (!key) return null;
  const hash = await sha256Hex(key);
  if (!hash) return null;
  for (const user of ACCESS_KEY_USERS) {
    if (user.keyHash === hash) return { name: user.name, admin: !!user.admin };
  }
  return null;
}

export function getAllowedIdentity(emails = []) {
  const list = Array.isArray(emails) ? emails : [emails];
  for (const raw of list) {
    const normalized = String(raw || '').trim().toLowerCase();
    if (!normalized) continue;
    for (const [name, identity] of Object.entries(KNOWN_IDENTITIES)) {
      if (identity.email.toLowerCase() === normalized) {
        return { name, email: identity.email };
      }
    }
  }
  return null;
}

// --- Identities -------------------------------------------------------------
export const KNOWN_IDENTITIES = {
  Dheeraj: {
    name: 'Dheeraj',
    email: 'saidheerajgummadi@gmail.com',
    aliases: ['dheeraj', 'gsaidheeraj', 'saidheeraj', 'saidheerajgummadi']
  },
  Lasya: {
    name: 'Lasya',
    email: 'lasyagogineni26@gmail.com',
    aliases: ['lasya', 'lasyagogineni', 'lasyagogineni26']
  }
};

export const IDENTITY_MODES = [
  { value: 'auto', label: 'Access-key identity (required)' }
];

export function inferIdentity(user = {}) {
  const exact = getAllowedIdentity([user.email]);
  if (exact) return { name: exact.name, email: exact.email, matched: exact.name };
  const haystack = [user.email, user.login, user.name].filter(Boolean).join(' ').toLowerCase();
  if (!haystack) return null;
  for (const [name, identity] of Object.entries(KNOWN_IDENTITIES)) {
    if (identity.aliases.some(alias => haystack.includes(alias))) {
      return { name, email: identity.email, matched: name };
    }
  }
  return null;
}

export function resolveActor(user = {}, identityMode = 'auto') {
  const login = String(user.login || '').trim();
  const exact = getAllowedIdentity([user.email]);
  if (exact) {
    return { name: exact.name, email: exact.email, login, mode: 'verified', detected: exact.name };
  }
  if (identityMode === 'Dheeraj' || identityMode === 'Lasya') {
    const known = KNOWN_IDENTITIES[identityMode];
    return { name: known.name, email: known.email, login, mode: identityMode, detected: null };
  }
  const githubIdentity = {
    name: String(user.name || '').trim() || login || 'GitHub User',
    email: String(user.email || '').trim() || (login ? `${login}@users.noreply.github.com` : ''),
    login,
    mode: 'github',
    detected: null
  };
  if (identityMode === 'github') return githubIdentity;
  const inferred = inferIdentity(user);
  if (inferred) {
    return { name: inferred.name, email: inferred.email, login, mode: 'auto', detected: inferred.name };
  }
  return { ...githubIdentity, mode: 'auto' };
}

export function actorLabel(actor) {
  if (!actor) return '';
  return actor.name || actor.email || actor.login || 'Unknown';
}

// --- Default lists (exact parity with the original tracker) -----------------
export const DEFAULT_LISTS = {
  owners: ['Dheeraj', 'Lasya', 'Joint'],
  incomeSources: ['Salary', 'Dividends', 'Rents', 'Book Sales', 'Instagram'],
  expenseTiers: ['Need', 'Want', 'Luxury'],
  expenseCategories: [
    'Beauty', 'Child', 'Health', 'Food', 'Housing', 'Utilities', 'Transport',
    'Shopping', 'Entertainment', 'Investment', 'Other'
  ],
  marriageSides: ['Dheeraj', 'Lasya'],
  marriageEvents: ['Engagement', 'Haldi', 'Mehendi', 'Sangeet', 'Wedding', 'Reception', 'Other'],
  marriageExpenseTypes: [
    'Venue', 'Catering', 'Jewellery', 'Outfits', 'Decor', 'Photography', 'Makeup',
    'Invites & Gifts', 'Travel & Stay', 'Music & Entertainment', 'Rituals / Puja', 'Other'
  ],
  marriagePayers: ['Dheeraj', 'Lasya'],
  corpusCategories: [
    'Indian Equities', 'US Stocks', 'International Equities', 'Mutual Funds', 'EPF', 'PPF', 'NPS',
    'Fixed Income', 'Bonds', 'Fixed Deposits', 'Debt Funds', 'Gold & Commodities', 'Real Estate',
    'Vehicle', 'ESOPs / RSUs', 'Cash & Liquid'
  ],
  savingsVehicles: [
    'Savings / Current Account', 'Fixed Deposit (FD)', 'Recurring Deposit (RD)', 'Mutual Fund',
    'Stocks', 'PPF', 'EPF / NPS', 'Gold', 'Insurance / ULIP', 'Other'
  ]
};

// Order + UI metadata for the Categories & Lists tab and the workbook matrix.
export const LIST_META = [
  { key: 'corpusCategories', title: 'CorpusIQ Investment Categories', badge: 'bg-indigo-50 text-indigo-700' },
  { key: 'expenseCategories', title: 'Expense Categories', badge: 'bg-amber-50 text-amber-700' },
  { key: 'expenseTiers', title: 'Expense Tiers', badge: 'bg-rose-50 text-rose-700' },
  { key: 'marriageEvents', title: 'Marriage Events', badge: 'bg-violet-50 text-violet-700' },
  { key: 'marriageExpenseTypes', title: 'Marriage — What Expense', badge: 'bg-amber-50 text-amber-700' },
  { key: 'marriageSides', title: 'Marriage — Whose Expense', badge: 'bg-rose-50 text-rose-700' },
  { key: 'marriagePayers', title: 'Marriage — Who Paid', badge: 'bg-emerald-50 text-emerald-700' },
  { key: 'incomeSources', title: 'Income Sources', badge: 'bg-emerald-50 text-emerald-700' },
  { key: 'savingsVehicles', title: 'Future Plans — How Saved (Vehicles)', badge: 'bg-teal-50 text-teal-700' },
  { key: 'owners', title: 'Owners', badge: 'bg-slate-100 text-slate-700' }
];

export const LIST_KEYS = Object.keys(DEFAULT_LISTS);

// --- Opening liability seed ---------------------------------------------------
// The house loan is tracked in the Loans ledger (with loan payments), so new
// workbooks start with no manual liabilities. Add debts via the Liabilities form.
export const DEFAULT_LIABILITY_SEED = {
  liabilities: [],
  liabilityPayments: []
};

// --- Fixed option lists (ported from the original forms) ---------------------
export const EXPENSE_PAYMENT_MODES = ['UPI', 'Credit Card', 'Debit Card', 'Net Banking', 'Cash', 'Auto-Debit / ECS'];
export const LOAN_PAYMENT_MODES = ['Auto-Debit / ECS', 'UPI', 'Net Banking', 'Cheque', 'Cash', 'Credit Card', 'Other'];
export const INVESTMENT_TYPES = ['SIP', 'Buy', 'Sell', 'Dividend Reinvest', 'Interest', 'Existing Holding'];
export const INVESTMENT_PHASES = ['Post-Marriage', 'Pre-Marriage'];
export const LIABILITY_TYPES = ['Debt', 'Home Loan', 'Personal Loan', 'Car Loan', 'Education Loan', 'Credit Card', 'Business Loan', 'Other'];

// --- GitHub Pages repo auto-detection ---------------------------------------
// On https://<owner>.github.io/<repo>/ the data repo defaults to owner/repo.
// On a user site (https://<owner>.github.io/) it defaults to owner/owner.github.io.
export function detectPagesRepo(loc = (typeof location !== 'undefined' ? location : null)) {
  if (!loc) return null;
  const host = String(loc.hostname || '').toLowerCase();
  const match = /^([a-z0-9](?:[a-z0-9-]*[a-z0-9])?)\.github\.io$/.exec(host);
  if (!match) return null;
  const owner = match[1];
  const firstSegment = String(loc.pathname || '').split('/').filter(Boolean)[0] || '';
  const repo = firstSegment.replace(/\.git$/i, '') || `${owner}.github.io`;
  return { owner, repo, full: `${owner}/${repo}`, source: 'pages' };
}

// Parses "owner/repo", "https://github.com/owner/repo(.git)", "github.com/owner/repo"
// or "git@github.com:owner/repo.git".
export function parseRepoInput(raw) {
  let value = String(raw == null ? '' : raw).trim();
  if (!value) return { ok: false, error: 'Enter the GitHub repository that stores the workbook (owner/repo).' };
  value = value.replace(/^git@github\.com:/i, '');
  value = value.replace(/^(?:https?:\/\/)?(?:www\.)?github\.com\//i, '');
  value = value.replace(/^\/+|\/+$/g, '').replace(/\.git$/i, '');
  const parts = value.split('/').filter(Boolean);
  if (parts.length < 2) {
    return { ok: false, error: 'Repository must look like "owner/repo" or "https://github.com/owner/repo".' };
  }
  const [owner, rawRepo] = parts;
  const repo = rawRepo.replace(/[?#].*$/, '').replace(/\.git$/i, '');
  const valid = /^[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?$/.test(owner) && /^[A-Za-z0-9._-]+$/.test(repo) && repo !== '.' && repo !== '..';
  if (!valid) {
    return { ok: false, error: 'Repository owner or name contains invalid characters.' };
  }
  return { ok: true, owner, repo, full: `${owner}/${repo}`, error: '' };
}

export function normalizeBranch(raw) {
  const value = String(raw == null ? '' : raw).trim().replace(/^refs\/heads\//, '').replace(/^\/+|\/+$/g, '');
  if (!value) return { ok: true, branch: DEFAULT_BRANCH };
  if (/\s/.test(value) || value.includes('..') || value.startsWith('-') || value.endsWith('.lock')) {
    return { ok: false, branch: '', error: 'Enter a valid branch name (for example "main").' };
  }
  return { ok: true, branch: value };
}

export function normalizeWorkbookPath(raw) {
  let value = String(raw == null ? '' : raw).trim().replace(/\\/g, '/');
  if (!value) return { ok: true, path: DEFAULT_WORKBOOK_PATH };
  value = value.replace(/^\/+|\/+$/g, '').replace(/\/{2,}/g, '/');
  const segments = value.split('/');
  if (!value || segments.some(seg => !seg || seg === '.' || seg === '..') || /^[A-Za-z]:/.test(value)) {
    return { ok: false, path: '', error: 'Enter a relative path inside the repository (for example data/wealth-tracker.xlsx).' };
  }
  if (!/\.xlsx$/i.test(value)) {
    return { ok: false, path: '', error: 'The workbook path must end with .xlsx.' };
  }
  return { ok: true, path: value };
}

export function makeRepoKey({ owner, repo, branch, path }) {
  return `${String(owner).toLowerCase()}/${String(repo).toLowerCase()}@${branch}:${path}`;
}

export function parseRepoKey(key) {
  const text = String(key || '');
  const m = /^([^/@]+)\/([^@]+)@([^:]+):(.+)$/.exec(text);
  if (!m) return null;
  return { owner: m[1], repo: m[2], branch: m[3], path: m[4] };
}

export function repoHtmlUrl(owner, repo) {
  return `https://github.com/${owner}/${repo}`;
}

export function workbookHtmlUrl(owner, repo, branch, path) {
  const encodedPath = String(path).split('/').map(encodeURIComponent).join('/');
  return `https://github.com/${owner}/${repo}/blob/${branch}/${encodedPath}`;
}

// Human readable GitHub setup guide shown inside the modal and README.
export const SETUP_GUIDE_STEPS = [
  'Preferred: put WEALTH_TRACKER_PAT (and WEALTH_TRACKER_REPO, optionally WEALTH_TRACKER_BRANCH and WEALTH_TRACKER_WORKBOOK_PATH) in a gitignored .env file and run the app through npm run dev. Secret names must not start with GITHUB_. The server reads the token from the env file and proxies GitHub requests without exposing it to the browser.',
  'For static hosting where no server env is available, create a fine-grained personal access token: GitHub → Settings → Developer settings → Personal access tokens → Fine-grained tokens → Generate new token.',
  'Repository access: choose "Only select repositories" and pick the repository that stores wealth-tracker.xlsx.',
  'Repository permissions: set "Contents" to "Read and write". No email or Account permissions are required.',
  'Access to the tracker is by personal access key only — anyone with a valid key can view and edit the shared workbook. No GitHub account or email verification is needed.'
];
