// ---------------------------------------------------------------------------
// Minimal GitHub REST API client (Contents API) for the browser and Node tests.
// Works against the real api.github.com and with an injected fetch() in tests.
// ---------------------------------------------------------------------------

import { GITHUB_API_BASE, GITHUB_API_VERSION, workbookHtmlUrl, repoHtmlUrl } from './config.js';

export class GitHubError extends Error {
  constructor(message, { status = 0, code = 'ERROR', path = '', details = null, cause = null } = {}) {
    super(message);
    this.name = 'GitHubError';
    this.status = status;
    this.code = code;
    this.path = path;
    this.details = details;
    this.cause = cause;
  }
}

// ---------- Base64 helpers (chunked, browser + Node) -------------------------
export function bytesToBase64(bytes) {
  const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  if (typeof Buffer !== 'undefined' && typeof btoa !== 'function') {
    return Buffer.from(data.buffer, data.byteOffset, data.byteLength).toString('base64');
  }
  // Chunked conversion avoids "Maximum call stack size exceeded" on large workbooks.
  const chunkSize = 0x2000;
  let binary = '';
  for (let i = 0; i < data.length; i += chunkSize) {
    const chunk = data.subarray(i, Math.min(i + chunkSize, data.length));
    let piece = '';
    for (let j = 0; j < chunk.length; j++) piece += String.fromCharCode(chunk[j]);
    binary += piece;
  }
  if (typeof btoa === 'function') return btoa(binary);
  return Buffer.from(binary, 'binary').toString('base64');
}

export function base64ToBytes(base64) {
  const clean = String(base64 || '').replace(/\s+/g, '');
  if (!clean) return new Uint8Array(0);
  if (typeof atob === 'function') {
    const binary = atob(clean);
    const out = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) out[i] = binary.charCodeAt(i);
    return out;
  }
  const buf = Buffer.from(clean, 'base64');
  const out = new Uint8Array(buf.length);
  out.set(buf);
  return out;
}

// ---------- Error helpers ------------------------------------------------------
export function isConflictError(err) {
  if (!err) return false;
  if (err instanceof GitHubError) {
    return err.status === 409 || err.status === 422 || err.code === 'CONFLICT' || err.code === 'UNPROCESSABLE';
  }
  return err.status === 409 || err.status === 422;
}

export function isNotFoundError(err) {
  return !!err && (err.status === 404 || err.code === 'NOT_FOUND' || err.code === 'PATH_IS_DIR' || err.code === 'PATH_IS_NOT_FILE');
}

export function friendlyGitHubError(err) {
  if (!err) return 'Unknown GitHub error.';
  if (err.code === 'NETWORK' || err.status === 0) {
    return "Could not reach GitHub. Check your internet connection — your changes stay queued on this device and will sync when you're back online.";
  }
  const status = Number(err.status) || 0;
  if (status === 401) {
    return 'GitHub rejected the token (401). It may be expired, revoked or mistyped. Create a new fine-grained token with Contents: Read and write and paste it in Setup.';
  }
  if (err.code === 'RATE_LIMIT' || status === 429) {
    return 'GitHub API rate limit reached. Wait a few minutes and try again.';
  }
  if (status === 403) {
    return 'GitHub refused this request (403). Make sure the token has Contents: Read and write access to this repository (and approve SSO for your organisation if required).';
  }
  if (status === 404) {
    return 'Repository, branch or workbook file was not found (404). Check owner/repo, branch, path and that your token has access to this repository.';
  }
  if (status === 409) {
    return 'The workbook changed on GitHub while saving (409 conflict). The tracker will refetch the latest workbook and replay your change.';
  }
  if (status === 422) {
    return 'GitHub could not apply this update (422). The tracker will refetch the latest workbook and retry.';
  }
  if (status === 413) {
    return 'The workbook is too large for the GitHub Contents API (413). Export a copy, archive old logs, or keep the workbook under 25 MB.';
  }
  return `GitHub request failed${status ? ` (${status})` : ''}: ${err.message || 'unknown error'}`;
}

function codeForStatus(status, data, headers) {
  const message = String((data && data.message) || '');
  if (status === 401) return 'AUTH';
  if (status === 404) return 'NOT_FOUND';
  if (status === 409) return 'CONFLICT';
  if (status === 422) return 'UNPROCESSABLE';
  if (status === 403 || status === 429) {
    const remaining = headers && typeof headers.get === 'function' ? headers.get('x-ratelimit-remaining') : null;
    if (remaining === '0' || /rate limit/i.test(message)) return 'RATE_LIMIT';
    return 'FORBIDDEN';
  }
  return 'HTTP_ERROR';
}

// ---------- Client -------------------------------------------------------------
export class GitHubClient {
  constructor({ token, apiBase = GITHUB_API_BASE, fetchImpl = null } = {}) {
    this.token = String(token || '').trim();
    this.apiBase = String(apiBase || GITHUB_API_BASE).replace(/\/+$/, '');
    const f = fetchImpl || (typeof fetch === 'function' ? fetch.bind(globalThis) : null);
    if (!f) throw new Error('fetch() is not available in this environment.');
    this.fetchImpl = f;
  }

  async request(method, path, { body, headers = {}, allow404 = false } = {}) {
    const url = /^https?:\/\//i.test(path) ? path : `${this.apiBase}${path}`;
    const finalHeaders = {
      Accept: 'application/vnd.github+json',
      'X-GitHub-Api-Version': GITHUB_API_VERSION,
      ...headers
    };
    if (this.token && !('Authorization' in finalHeaders)) finalHeaders.Authorization = `Bearer ${this.token}`;
    const init = { method, headers: finalHeaders };
    if (body !== undefined) {
      finalHeaders['Content-Type'] = 'application/json';
      init.body = JSON.stringify(body);
    }

    let res;
    try {
      res = await this.fetchImpl(url, init);
    } catch (cause) {
      throw new GitHubError(`Network error contacting GitHub: ${(cause && cause.message) || 'request failed'}`, {
        status: 0, code: 'NETWORK', path, cause
      });
    }

    let data = null;
    const text = await res.text();
    if (text) {
      try { data = JSON.parse(text); } catch { data = { message: text.slice(0, 500) }; }
    }

    if (!res.ok) {
      const message = (data && data.message) || `GitHub request failed with status ${res.status}`;
      const code = codeForStatus(res.status, data, res.headers);
      const err = new GitHubError(message, { status: res.status, code, path, details: data });
      if (allow404 && res.status === 404) return { notFound: true, error: err, data };
      throw err;
    }
    return data;
  }

  async getUser() {
    const data = await this.request('GET', '/user');
    return {
      login: String(data.login || ''),
      name: String(data.name || ''),
      email: String(data.email || ''),
      avatarUrl: String(data.avatar_url || '')
    };
  }

  async getUserEmails() {
    try {
      const data = await this.request('GET', '/user/emails');
      if (!Array.isArray(data)) return [];
      return data.map(item => ({
        email: String((item && item.email) || ''),
        verified: !!(item && item.verified),
        primary: !!(item && item.primary)
      })).filter(item => item.email);
    } catch (err) {
      if (err && (err.status === 403 || err.status === 404)) return [];
      throw err;
    }
  }

  async getRepo(owner, repo) {
    const data = await this.request('GET', `/repos/${encodeURIComponent(owner)}/${encodeURIComponent(repo)}`);
    return {
      owner: (data.owner && data.owner.login) || owner,
      repo: data.name || repo,
      fullName: data.full_name || `${owner}/${repo}`,
      defaultBranch: data.default_branch || 'main',
      htmlUrl: data.html_url || repoHtmlUrl(owner, repo),
      private: !!data.private,
      permissions: data.permissions || null
    };
  }

  async getBranch(owner, repo, branch) {
    const data = await this.request(
      'GET',
      `/repos/${encodeURIComponent(owner)}/${encodeURIComponent(repo)}/branches/${encodeURIComponent(branch)}`
    );
    return { name: data.name || branch, sha: (data.commit && data.commit.sha) || '' };
  }

  async getBlob(owner, repo, sha) {
    const data = await this.request(
      'GET',
      `/repos/${encodeURIComponent(owner)}/${encodeURIComponent(repo)}/git/blobs/${encodeURIComponent(sha)}`
    );
    return { sha: data.sha || sha, size: data.size || 0, encoding: data.encoding || 'base64', content: data.content || '' };
  }

  async getFile(owner, repo, path, ref = '') {
    const encodedPath = String(path).split('/').map(encodeURIComponent).join('/');
    const query = ref ? `?ref=${encodeURIComponent(ref)}` : '';
    const data = await this.request(
      'GET',
      `/repos/${encodeURIComponent(owner)}/${encodeURIComponent(repo)}/contents/${encodedPath}${query}`
    );
    if (Array.isArray(data) || (data && data.type && data.type !== 'file')) {
      throw new GitHubError(`Path "${path}" is not a file.`, { status: 0, code: 'PATH_IS_NOT_FILE', path });
    }
    const meta = {
      sha: data.sha || '',
      size: Number(data.size) || 0,
      name: data.name || String(path).split('/').pop(),
      path: data.path || path,
      htmlUrl: data.html_url || workbookHtmlUrl(owner, repo, ref, path)
    };
    let contentBase64 = typeof data.content === 'string' ? data.content : '';
    if (data.encoding && data.encoding !== 'base64') contentBase64 = '';
    let bytes;
    if (contentBase64.replace(/\s+/g, '').length > 0) {
      bytes = base64ToBytes(contentBase64);
    } else if (meta.size > 0 || !data.content) {
      // Files larger than 1 MB come back with an empty content field from the
      // Contents API — fall back to the Git Blobs API (up to 100 MB).
      const blob = await this.getBlob(owner, repo, meta.sha);
      bytes = base64ToBytes(blob.content || '');
    } else {
      bytes = new Uint8Array(0);
    }
    return { ...meta, size: bytes.length || meta.size, bytes };
  }

  async putFile(owner, repo, path, { contentBase64, message, sha = '', branch = '' }) {
    if (typeof contentBase64 !== 'string') throw new Error('putFile requires contentBase64.');
    const encodedPath = String(path).split('/').map(encodeURIComponent).join('/');
    const body = { message: message || 'Update workbook', content: contentBase64 };
    if (sha) body.sha = sha;
    if (branch) body.branch = branch;
    const data = await this.request(
      'PUT',
      `/repos/${encodeURIComponent(owner)}/${encodeURIComponent(repo)}/contents/${encodedPath}`,
      { body }
    );
    return {
      sha: (data.content && data.content.sha) || '',
      commitSha: (data.commit && data.commit.sha) || '',
      htmlUrl: (data.content && data.content.html_url) || workbookHtmlUrl(owner, repo, branch, path),
      size: (data.content && data.content.size) || 0,
      branch
    };
  }
}
