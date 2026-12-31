// Minimal zero-dependency env/secrets loader shared by dev/build scripts.
// Reads gitignored env files from the repo root and lets real process.env
// values override them. Secrets are never logged.

import fs from 'node:fs';
import path from 'node:path';

const ENV_FILES = ['.env', '.env.local', '.env.secrets', 'secrets.env'];

export function parseEnvText(text) {
  const out = {};
  for (const rawLine of String(text || '').split(/\r?\n/)) {
    let line = rawLine.trim();
    if (!line || line.startsWith('#')) continue;
    if (line.startsWith('export ')) line = line.slice(7).trim();
    const eq = line.indexOf('=');
    if (eq <= 0) continue;
    const key = line.slice(0, eq).trim();
    if (!/^[A-Za-z_][A-Za-z0-9_]*$/.test(key)) continue;
    let value = line.slice(eq + 1).trim();
    if ((value.startsWith('"') && value.endsWith('"')) || (value.startsWith("'") && value.endsWith("'"))) {
      value = value.slice(1, -1);
    }
    // Support inline comments on unquoted values.
    if (!/^['"]/.test(rawLine) && !value.includes(' ')) {
      const hash = value.indexOf('#');
      if (hash >= 0) value = value.slice(0, hash).trim();
    }
    out[key] = value;
  }
  return out;
}

export function loadEnvVars(rootDir, { env = process.env } = {}) {
  const merged = {};
  for (const name of ENV_FILES) {
    const file = path.join(rootDir, name);
    try {
      if (fs.existsSync(file) && fs.statSync(file).isFile()) {
        Object.assign(merged, parseEnvText(fs.readFileSync(file, 'utf8')));
      }
    } catch { /* ignore unreadable optional env file */ }
  }
  for (const [key, value] of Object.entries(env || {})) {
    if (value !== undefined && value !== null && value !== '') merged[key] = String(value);
  }
  return merged;
}

export function readGitHubSecrets(rootDir, opts = {}) {
  const vars = loadEnvVars(rootDir, opts);
  // Secret names intentionally avoid the reserved GITHUB_ prefix enforced by
  // deployment platforms / GitHub Actions.
  const token = String(vars.WEALTH_TRACKER_PAT || vars.GH_TOKEN || '').trim();
  return {
    token,
    repo: String(vars.WEALTH_TRACKER_REPO || vars.GH_REPO || '').trim(),
    branch: String(vars.WEALTH_TRACKER_BRANCH || 'main').trim() || 'main',
    path: String(vars.WEALTH_TRACKER_WORKBOOK_PATH || 'data/wealth-tracker.xlsx').trim() || 'data/wealth-tracker.xlsx'
  };
}
