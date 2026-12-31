#!/usr/bin/env node
// Generates the deployment-only runtime config for static hosting (GitHub Pages).
// Reads WEALTH_TRACKER_* values from process.env (CI repository secrets) or a
// local gitignored .env file. The generated file goes into _site/ by default
// (which is gitignored) and is never part of source control.

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { readGitHubSecrets } from './load-env.mjs';

export const DEFAULT_OUT_REL = '_site/assets/js/runtime-config.js';
const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

export function writeStaticRuntimeConfig({ rootDir = ROOT, outFile = path.join(rootDir, DEFAULT_OUT_REL), env = process.env } = {}) {
  const secrets = readGitHubSecrets(rootDir, { env });
  const enabled = !!(secrets.token && secrets.repo);
  const config = {
    github: enabled
      ? {
          enabled: true,
          repo: secrets.repo,
          branch: secrets.branch,
          path: secrets.path,
          token: secrets.token,
          via: 'deploy-secrets'
        }
      : { enabled: false }
  };
  const body = `// AUTO-GENERATED deployment runtime config — do not commit.\nwindow.__WEALTH_TRACKER_RUNTIME_CONFIG__ = ${JSON.stringify(config)};\n`;
  fs.mkdirSync(path.dirname(outFile), { recursive: true });
  fs.writeFileSync(outFile, body, 'utf8');
  return { enabled, repo: secrets.repo, branch: secrets.branch, path: secrets.path, outFile };
}

const isDirectRun = process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isDirectRun) {
  const args = process.argv.slice(2);
  const outFlag = args.indexOf('--out');
  const outFile = outFlag >= 0 && args[outFlag + 1]
    ? path.resolve(args[outFlag + 1])
    : path.join(ROOT, DEFAULT_OUT_REL);
  const result = writeStaticRuntimeConfig({ rootDir: ROOT, outFile });
  if (result.enabled) {
    console.log(`Wrote static runtime config for ${result.repo}@${result.branch}:${result.path} (token not logged).`);
  } else {
    console.warn('WEALTH_TRACKER_PAT or WEALTH_TRACKER_REPO is missing — wrote static runtime config with GitHub sync disabled.');
  }
}
