#!/usr/bin/env node
// Tiny zero-dependency static file server for local development and E2E tests.

import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { readGitHubSecrets } from './load-env.mjs';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

const MIME_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.htm': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.woff2': 'font/woff2',
  '.woff': 'font/woff',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.ico': 'image/x-icon',
  '.txt': 'text/plain; charset=utf-8',
  '.md': 'text/markdown; charset=utf-8',
  '.map': 'application/json; charset=utf-8'
};

const LOCAL_WORKBOOK_REL = 'data/wealth-tracker.xlsx';
const MAX_LOCAL_WORKBOOK_BYTES = 25 * 1024 * 1024;
const MAX_PROXY_BODY_BYTES = 35 * 1024 * 1024;
const GITHUB_API_ORIGIN = 'https://api.github.com';

function isBlockedStaticPath(pathname) {
  const segments = String(pathname || '').split('/').filter(Boolean);
  return segments.some(seg => seg.startsWith('.') || /^(?:secrets?\.env|.*\.env)$/i.test(seg));
}

function sendJson(res, status, payload) {
  const body = JSON.stringify(payload);
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Content-Length': Buffer.byteLength(body),
    'Cache-Control': 'no-store'
  });
  res.end(body);
}

async function readRequestBody(req, maxBytes) {
  const chunks = [];
  let total = 0;
  for await (const chunk of req) {
    total += chunk.length;
    if (total > maxBytes) {
      const err = new Error('Workbook is too large to save locally (limit 25 MB).');
      err.statusCode = 413;
      throw err;
    }
    chunks.push(chunk);
  }
  return Buffer.concat(chunks);
}

export function startServer({
  port = 0,
  host = '127.0.0.1',
  root = ROOT,
  quiet = false,
  loadSecrets = true,
  githubApiOrigin = GITHUB_API_ORIGIN
} = {}) {
  const rootDir = path.resolve(root);
  const localWorkbookPath = path.join(rootDir, LOCAL_WORKBOOK_REL);
  const secrets = loadSecrets ? readGitHubSecrets(rootDir) : { token: '', repo: '', branch: 'main', path: LOCAL_WORKBOOK_REL };
  const upstreamOrigin = String(githubApiOrigin || GITHUB_API_ORIGIN).replace(/\/+$/, '');
  const server = http.createServer(async (req, res) => {
    try {
      const reqUrl = new URL(req.url || '/', 'http://localhost');
      let pathname;
      try { pathname = decodeURIComponent(reqUrl.pathname); } catch {
        res.writeHead(400, { 'Content-Type': 'text/plain; charset=utf-8' });
        res.end('Bad Request');
        return;
      }

      // Server-side app config: exposes whether local disk sync and env-file
      // GitHub sync are available, but NEVER sends the token to the browser.
      if (pathname === '/api/app-config' && (req.method === 'GET' || req.method === 'HEAD')) {
        sendJson(res, 200, {
          ok: true,
          localSync: true,
          workbook: LOCAL_WORKBOOK_REL,
          github: secrets.token && secrets.repo
            ? { enabled: true, repo: secrets.repo, branch: secrets.branch, path: secrets.path, via: 'env' }
            : { enabled: false, via: 'env' }
        });
        return;
      }

      // Dev proxy: forwards GitHub REST calls with the PAT from the secrets env
      // file, so the browser never sees or stores the actual token.
      if (pathname.startsWith('/api/github/')) {
        if (!secrets.token) {
          sendJson(res, 503, { message: 'WEALTH_TRACKER_PAT is not configured in the server secrets env file (.env).' });
          return;
        }
        const method = String(req.method || 'GET').toUpperCase();
        const targetPath = pathname.slice('/api/github'.length) + reqUrl.search;
        if (!targetPath.startsWith('/')) {
          sendJson(res, 400, { message: 'Invalid GitHub proxy path.' });
          return;
        }
        const body = (method === 'GET' || method === 'HEAD')
          ? undefined
          : await readRequestBody(req, MAX_PROXY_BODY_BYTES);
        const headers = {
          Accept: req.headers.accept || 'application/vnd.github+json',
          'X-GitHub-Api-Version': req.headers['x-github-api-version'] || '2022-11-28',
          Authorization: `Bearer ${secrets.token}`,
          'User-Agent': 'wealth-tracker-local-dev'
        };
        if (req.headers['content-type']) headers['Content-Type'] = req.headers['content-type'];
        let upstream;
        try {
          upstream = await fetch(upstreamOrigin + targetPath, { method, headers, body });
        } catch (err) {
          sendJson(res, 502, { message: `Could not reach GitHub: ${(err && err.message) || 'network error'}` });
          return;
        }
        const upstreamBody = Buffer.from(await upstream.arrayBuffer());
        const outHeaders = {
          'Content-Type': upstream.headers.get('content-type') || 'application/json; charset=utf-8',
          'Cache-Control': 'no-store'
        };
        for (const name of ['x-ratelimit-remaining', 'x-ratelimit-reset', 'x-ratelimit-limit']) {
          const value = upstream.headers.get(name);
          if (value) outHeaders[name] = value;
        }
        res.writeHead(upstream.status, outHeaders);
        res.end(upstreamBody);
        return;
      }

      // Local dev helper: the browser probes this endpoint to know it can
      // write edits straight back to data/wealth-tracker.xlsx on disk.
      if (pathname === '/api/local-sync' && (req.method === 'GET' || req.method === 'HEAD')) {
        sendJson(res, 200, {
          ok: true,
          service: 'wealth-tracker-local-sync',
          workbook: LOCAL_WORKBOOK_REL
        });
        return;
      }
      if (pathname === '/api/local-workbook' && req.method === 'PUT') {
        const body = await readRequestBody(req, MAX_LOCAL_WORKBOOK_BYTES);
        if (body.length < 4 || body[0] !== 0x50 || body[1] !== 0x4b) {
          sendJson(res, 400, { ok: false, error: 'Request body is not a valid .xlsx workbook.' });
          return;
        }
        await fs.promises.mkdir(path.dirname(localWorkbookPath), { recursive: true });
        const tmpPath = `${localWorkbookPath}.tmp-${process.pid}-${Date.now()}`;
        try {
          await fs.promises.writeFile(tmpPath, body);
          await fs.promises.rename(tmpPath, localWorkbookPath);
        } catch (err) {
          await fs.promises.rm(tmpPath, { force: true }).catch(() => {});
          const locked = err && (err.code === 'EBUSY' || err.code === 'EPERM' || err.code === 'EACCES');
          sendJson(res, locked ? 423 : 500, {
            ok: false,
            error: locked
              ? 'Could not overwrite data/wealth-tracker.xlsx — close it in Excel/WPS and try again.'
              : `Could not write data/wealth-tracker.xlsx: ${(err && err.message) || 'unknown error'}`
          });
        }
        if (!res.headersSent) {
          sendJson(res, 200, {
            ok: true,
            path: LOCAL_WORKBOOK_REL,
            bytes: body.length,
            savedAt: new Date().toISOString()
          });
        }
        return;
      }

      if (req.method !== 'GET' && req.method !== 'HEAD') {
        res.writeHead(405, { 'Content-Type': 'text/plain; charset=utf-8', Allow: 'GET, HEAD, PUT' });
        res.end('Method Not Allowed');
        return;
      }
      if (isBlockedStaticPath(pathname)) {
        res.writeHead(403, { 'Content-Type': 'text/plain; charset=utf-8' });
        res.end('Forbidden');
        return;
      }
      if (pathname.endsWith('/')) pathname += 'index.html';
      const filePath = path.resolve(rootDir, '.' + pathname);
      if (filePath !== rootDir && !filePath.startsWith(rootDir + path.sep)) {
        res.writeHead(403, { 'Content-Type': 'text/plain; charset=utf-8' });
        res.end('Forbidden');
        return;
      }
      let stat;
      try { stat = fs.statSync(filePath); } catch { stat = null; }
      if (!stat || stat.isDirectory()) {
        res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
        res.end('Not Found');
        return;
      }
      const ext = path.extname(filePath).toLowerCase();
      const headers = {
        'Content-Type': MIME_TYPES[ext] || 'application/octet-stream',
        'Content-Length': stat.size,
        'Cache-Control': 'no-store, no-cache, must-revalidate',
        'Pragma': 'no-cache'
      };
      res.writeHead(200, headers);
      if (req.method === 'HEAD') { res.end(); return; }
      fs.createReadStream(filePath).pipe(res);
    } catch (err) {
      res.writeHead(500, { 'Content-Type': 'text/plain; charset=utf-8' });
      res.end(`Server error: ${err && err.message}`);
    }
  });

  return new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(port, host, () => {
      const addr = server.address();
      const actualPort = typeof addr === 'object' && addr ? addr.port : port;
      const url = `http://${host}:${actualPort}/`;
      if (!quiet) console.log(`Wealth Tracker dev server running at ${url}`);
      resolve({
        server,
        port: actualPort,
        url,
        close: () => new Promise(res => server.close(() => res()))
      });
    });
  });
}

const isDirectRun = process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isDirectRun) {
  let port = Number(process.env.PORT) || 4173;
  const args = process.argv.slice(2);
  const portFlag = args.indexOf('--port');
  if (portFlag >= 0 && args[portFlag + 1]) port = Number(args[portFlag + 1]) || port;
  startServer({ port }).catch(err => {
    console.error(`Could not start server: ${err.message}`);
    process.exit(1);
  });
}
