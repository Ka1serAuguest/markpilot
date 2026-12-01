import http from 'node:http';
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import crypto from 'node:crypto';
import { pipeline } from 'node:stream/promises';
import { fileURLToPath } from 'node:url';
import { WebSocketServer } from 'ws';
import {
  applyMarkdownMutation,
  assertBaseRevision,
  canonicalizePath,
  detectFileCategory,
  extractMarkdownStructure,
  isPathWithin,
  makeRevision,
  normalizeLf,
  sha256Hex,
  studioError,
  writeFileAtomic,
} from './live-hub.mjs';
import { readSpreadsheet, writeSpreadsheetFromUniver, applyAiSpreadsheetEdits } from './office-xlsx.mjs';
import { readDocx, writeDocxBlocks, canvasEditorDataToBlocks, applyAiDocxEdits } from './office-docx.mjs';
import { readPptx, writePptxDeck, applyAiPptxEdits } from './office-pptx.mjs';
import {
  probeMedia, streamMediaHttp, captureVideoFrame, clipVideoSegment, findSidecarSubtitles,
  extractAudioWaveform, extractMediaThumbnails, parseSubtitles, writeSubtitles,
} from './media-tools.mjs';
import { convertMarkdownToDocx, convertDocxToMarkdown, convertSpreadsheetToMarkdown } from './doc-convert.mjs';
import { scanWorkspaceFiles, searchWorkspaceContent } from './workspace-index.mjs';

export { scanWorkspaceFiles } from './workspace-index.mjs';

const STATIC_MIMES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.mjs': 'application/javascript; charset=utf-8',
  '.cjs': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.bmp': 'image/bmp',
  '.ico': 'image/x-icon',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.ttf': 'font/ttf',
  '.otf': 'font/otf',
  '.map': 'application/json; charset=utf-8',
};

const IMAGE_EXTS = new Set(['.png', '.jpg', '.jpeg', '.gif', '.webp', '.svg', '.bmp', '.ico', '.avif']);
const DOWNLOAD_MIMES = {
  ...STATIC_MIMES,
  '.md': 'text/markdown', '.markdown': 'text/markdown', '.mdx': 'text/markdown',
  '.txt': 'text/plain', '.csv': 'text/csv', '.tsv': 'text/tab-separated-values',
  '.xml': 'application/xml', '.yaml': 'application/yaml', '.yml': 'application/yaml', '.zip': 'application/zip',
  '.py': 'text/x-python', '.log': 'text/plain', '.tex': 'application/x-tex',
  '.vtt': 'text/vtt', '.srt': 'application/x-subrip', '.pdf': 'application/pdf',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.xls': 'application/vnd.ms-excel',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  '.mp4': 'video/mp4', '.m4v': 'video/mp4', '.webm': 'video/webm', '.mkv': 'video/x-matroska',
  '.mov': 'video/quicktime', '.avi': 'video/x-msvideo', '.mp3': 'audio/mpeg', '.wav': 'audio/wav',
  '.ogg': 'audio/ogg', '.m4a': 'audio/mp4', '.flac': 'audio/flac', '.avif': 'image/avif',
};
const OFFICE_READERS = { xlsx: readSpreadsheet, docx: readDocx, pptx: readPptx };
const ERROR_STATUS = {
  STUDIO_BAD_REQUEST: 400,
  STUDIO_FORBIDDEN: 403,
  ENOENT: 404, STUDIO_FILE_NOT_FOUND: 404, MP_FILE_MISSING: 404,
  STUDIO_STALE_REVISION: 409, STUDIO_ROLLBACK_CONFLICT: 409,
  EEXIST: 409, ENOTEMPTY: 409, MP_FILE_CONFLICT: 409, MP_LIVE_STALE: 409, MP_SAVE_BUSY: 409,
  MP_BINARY: 422, MP_ENCODING: 422,
};

function sendJson(res, status, payload) {
  const raw = JSON.stringify(payload);
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Methods': 'GET, POST, PUT, OPTIONS',
    'Access-Control-Allow-Headers': 'Content-Type',
  });
  res.end(raw);
}

async function readJsonBody(req, maxBytes = 64 * 1024 * 1024) {
  const chunks = [];
  let total = 0;
  for await (const chunk of req) {
    total += chunk.length;
    if (total > maxBytes) {
      throw studioError('STUDIO_BAD_REQUEST', `Request body exceeds ${maxBytes} bytes`);
    }
    chunks.push(chunk);
  }
  const raw = Buffer.concat(chunks).toString('utf8');
  let body;
  try {
    body = raw ? JSON.parse(raw) : {};
  } catch {
    throw studioError('STUDIO_BAD_REQUEST', 'Invalid JSON request body.');
  }
  if (!body || typeof body !== 'object' || Array.isArray(body)) {
    throw studioError('STUDIO_BAD_REQUEST', 'The request body must be a JSON object.');
  }
  return body;
}

function requirePath(value, name = 'filePath') {
  if (typeof value !== 'string' || !value.trim() || value.includes('\0')) {
    throw studioError('STUDIO_BAD_REQUEST', `A valid ${name} is required.`);
  }
  return value;
}

function entryPath(value, name) {
  const absolute = path.resolve(requirePath(value, name));
  // Rename and unlink operate on the directory entry itself, including symlinks.
  return path.join(canonicalizePath(path.dirname(absolute)), path.basename(absolute));
}

function queryFlag(value) {
  return value === true || value === 'true' || value === '1';
}

async function ifExists(fn) {
  try {
    return await fn();
  } catch (error) {
    if (error.code === 'ENOENT') return null;
    throw error;
  }
}

function missingRevision(kind) {
  return `rev1:${kind}:0:new`;
}

async function downloadFile(res, filePath) {
  const stat = await fsp.stat(filePath);
  if (!stat.isFile()) throw studioError('STUDIO_BAD_REQUEST', 'Only files can be downloaded.');
  const handle = await fsp.open(filePath, 'r');
  try {
    const name = encodeURIComponent(path.basename(filePath)).replace(/[!'()*]/g, (char) =>
      `%${char.charCodeAt(0).toString(16).toUpperCase()}`);
    res.writeHead(200, {
      'Content-Type': DOWNLOAD_MIMES[path.extname(filePath).toLowerCase()]?.split(';', 1)[0] || 'application/octet-stream',
      'Content-Length': (await handle.stat()).size,
      'Content-Disposition': `attachment; filename*=UTF-8''${name}`,
      'Access-Control-Allow-Origin': '*',
      'Access-Control-Expose-Headers': 'Content-Disposition',
      'Cache-Control': 'no-store',
    });
    await pipeline(handle.createReadStream(), res);
  } finally {
    await handle.close();
  }
}

async function mediaCacheDir(dataDir, create = false) {
  const directory = path.join(await fsp.realpath(dataDir), 'media-cache');
  if (create) await fsp.mkdir(directory, { recursive: true });
  const stat = await fsp.lstat(directory);
  if (!stat.isDirectory() || await fsp.realpath(directory) !== directory) {
    throw studioError('STUDIO_FORBIDDEN', 'Invalid media cache directory.');
  }
  return directory;
}

async function serveThumbnail(req, res, directory, requested) {
  const target = path.resolve(directory, requirePath(requested, 'file'));
  if (path.dirname(target) !== directory || !/^thumb-[0-9a-f]{64}-\d+\.jpg$/.test(path.basename(target))) {
    throw studioError('STUDIO_FORBIDDEN', 'Thumbnail path is outside the media cache.');
  }
  const stat = await fsp.lstat(target);
  if (!stat.isFile() || await fsp.realpath(target) !== target) {
    throw studioError('STUDIO_FORBIDDEN', 'Invalid cached thumbnail.');
  }
  const file = await fsp.open(target, fs.constants.O_RDONLY | (fs.constants.O_NOFOLLOW || 0));
  try {
    const opened = await file.stat();
    if (!opened.isFile() || opened.dev !== stat.dev || opened.ino !== stat.ino ||
        await fsp.realpath(target) !== target) {
      throw studioError('STUDIO_FORBIDDEN', 'Invalid cached thumbnail.');
    }
    res.writeHead(200, {
      'Content-Type': 'image/jpeg',
      'Content-Length': opened.size,
      'Cache-Control': 'private, max-age=31536000, immutable',
      'X-Content-Type-Options': 'nosniff',
    });
    if (req.method === 'HEAD') res.end();
    else await pipeline(file.createReadStream(), res);
  } finally {
    await file.close();
  }
}

function subtitleFile(value) {
  const filePath = canonicalizePath(requirePath(value, 'path'));
  if (!/\.(?:vtt|srt)$/i.test(filePath)) {
    throw studioError('STUDIO_BAD_REQUEST', 'The subtitle path must end in .vtt or .srt.');
  }
  return filePath;
}

async function rawRevision(filePath, kind) {
  const hash = crypto.createHash('sha256');
  let size = 0;
  for await (const chunk of fs.createReadStream(filePath)) {
    hash.update(chunk);
    size += chunk.length;
  }
  return `rev1:${kind}:${size}:${hash.digest('hex')}`;
}

async function serveStaticFile(res, rootDir, relUrlPath) {
  const safeRel = decodeURIComponent(relUrlPath.split('?')[0]).replace(/^\/+/, '');
  const resolved = path.resolve(rootDir, safeRel);
  const rootResolved = path.resolve(rootDir);
  if (resolved !== rootResolved && !resolved.startsWith(rootResolved + path.sep)) {
    res.writeHead(403, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('Forbidden');
    return;
  }

  let stat;
  try {
    stat = await fsp.stat(resolved);
  } catch {
    res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('Not found');
    return;
  }
  if (stat.isDirectory()) {
    const idx = path.join(resolved, 'index.html');
    if (fs.existsSync(idx)) {
      return serveStaticFile(res, rootDir, path.posix.join(safeRel, 'index.html'));
    }
    res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('Directory listing disabled');
    return;
  }

  const ext = path.extname(resolved).toLowerCase();
  const contentType = STATIC_MIMES[ext] || 'application/octet-stream';
  const cache = /\.(woff2?|ttf|min\.js)$/i.test(resolved)
    ? 'public, max-age=86400'
    : 'no-cache';

  res.writeHead(200, {
    'Content-Type': contentType,
    'Content-Length': stat.size,
    'Cache-Control': cache,
    'Access-Control-Allow-Origin': '*',
  });
  fs.createReadStream(resolved).pipe(res);
}

/**
 * Decodes MarkPilot `dsh-bridge.js` relative image route:
 * `/s/<token>/markpilot/img/E%3A/agy/demo/assets/pic.png` -> `E:/agy/demo/assets/pic.png`
 * MUST return `404` with `Content-Type: text/plain` on `C%3A/__dshmd_probe__/probe.png`!
 */
async function serveMarkpilotImage(res, encodedTail) {
  let decoded;
  try {
    decoded = encodedTail
      .split('?')[0]
      .split('/')
      .filter(Boolean)
      .map((seg) => decodeURIComponent(seg))
      .join('/');
  } catch {
    res.writeHead(400, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('bad image path');
    return;
  }

  if (decoded.includes('__dshmd_probe__')) {
    res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('not found');
    return;
  }

  if (process.platform !== 'win32') {
    if (/^Z:\//i.test(decoded)) {
      decoded = decoded.slice(2);
    } else if (!decoded.startsWith('/') && !/^[A-Za-z]:\//.test(decoded)) {
      decoded = '/' + decoded;
    }
  }

  if (!/^[A-Za-z]:\//.test(decoded) && !decoded.startsWith('/')) {
    res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('not found');
    return;
  }

  const target = path.resolve(decoded);
  const ext = path.extname(target).toLowerCase();
  if (!IMAGE_EXTS.has(ext)) {
    res.writeHead(403, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('unsupported image extension');
    return;
  }

  let stat;
  try {
    stat = await fsp.stat(target);
  } catch {
    res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('not found');
    return;
  }
  if (!stat.isFile()) {
    res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('not found');
    return;
  }

  res.writeHead(200, {
    'Content-Type': STATIC_MIMES[ext] || 'application/octet-stream',
    'Content-Length': stat.size,
    'Cache-Control': 'no-cache',
    'Access-Control-Allow-Origin': '*',
  });
  fs.createReadStream(target).pipe(res);
}

export class StudioDaemon {
  constructor({ hub, pluginRoot, defaultWorkspace, preferredPort = 0 }) {
    this.hub = hub;
    this.pluginRoot = path.resolve(pluginRoot);
    this.defaultWorkspace = canonicalizePath(defaultWorkspace || process.cwd());
    this.preferredPort = preferredPort;
    this.token = crypto.randomBytes(24).toString('hex');
    this.port = 0;
    this.server = null;
    this.wss = null;
    this.wsClients = new Set();
    this.fileWatchers = new Map();
    this.workspaceWatchers = new Map();
    this.ignoreWatchUntil = new Map();
  }

  suppressWatch(filePath, durationMs = 1000) {
    const canon = canonicalizePath(filePath);
    if (this.fileWatchers.has(canon)) this.ignoreWatchUntil.set(canon, Date.now() + durationMs);
  }

  get origin() {
    return `http://127.0.0.1:${this.port}`;
  }

  get wsOrigin() {
    return `ws://127.0.0.1:${this.port}`;
  }

  get baseUrl() {
    return `${this.origin}/s/${this.token}`;
  }

  get wsUrl() {
    return `${this.wsOrigin}/s/${this.token}/ws`;
  }

  workbenchUrl(params = {}) {
    const qs = new URLSearchParams();
    for (const [k, v] of Object.entries(params)) {
      if (v !== undefined && v !== null && v !== '') qs.set(k, String(v));
    }
    const query = qs.toString();
    return `${this.baseUrl}/workbench/index.html${query ? '?' + query : ''}`;
  }

  watchFile(filePath) {
    const canon = canonicalizePath(filePath);
    if (this.fileWatchers.has(canon) || !fs.existsSync(canon)) return;
    try {
      let debounce = null;
      const name = path.basename(canon);
      // Watch the directory entry so the watch survives an atomic replacement of its inode.
      const watcher = fs.watch(path.dirname(canon), { persistent: false }, (_event, changedName) => {
        if (changedName != null && changedName !== name) return;
        if (Date.now() < (this.ignoreWatchUntil.get(canon) || 0)) return;
        this.ignoreWatchUntil.delete(canon);
        clearTimeout(debounce);
        debounce = setTimeout(() => {
          if (Date.now() < (this.ignoreWatchUntil.get(canon) || 0)) return;
          this.hub.broadcast({
            type: 'disk-changed',
            filePath: canon,
            fileKind: detectFileCategory(canon),
            at: Date.now(),
          });
        }, 180).unref();
      });
      watcher.on('error', () => this._unwatchFile(canon));
      watcher.on('close', () => clearTimeout(debounce));
      this.fileWatchers.set(canon, watcher);
    } catch {
      // ignore fs.watch platform edge cases
    }
  }

  _unwatchFile(filePath) {
    this.fileWatchers.get(filePath)?.close();
    this.fileWatchers.delete(filePath);
    this.ignoreWatchUntil.delete(filePath);
  }

  watchWorkspace(wsRoot) {
    const workspaceRoot = canonicalizePath(wsRoot);
    if (this.workspaceWatchers.has(workspaceRoot)) return;
    try {
      if (!fs.statSync(workspaceRoot).isDirectory()) return;
      const entry = { watcher: null, debounce: null };
      entry.watcher = fs.watch(workspaceRoot, { recursive: true, persistent: false }, (event, name) => {
        if (event !== 'rename' || name?.includes('.studio-tmp-')) return;
        clearTimeout(entry.debounce);
        entry.debounce = setTimeout(() => {
          this.hub.broadcast({ type: 'workspace-changed', workspaceRoot, at: Date.now() });
        }, 180).unref();
      });
      entry.watcher.on('error', () => this._unwatchWorkspace(workspaceRoot));
      this.workspaceWatchers.set(workspaceRoot, entry);
    } catch {
      // The root may be unavailable on mounts that do not support fs.watch.
    }
  }

  _unwatchWorkspace(root) {
    const entry = this.workspaceWatchers.get(root);
    if (!entry) return;
    clearTimeout(entry.debounce);
    entry.watcher.close();
    this.workspaceWatchers.delete(root);
  }

  _closeWatchers(fromPath) {
    const filePaths = [...this.fileWatchers.keys()].filter((filePath) => isPathWithin(fromPath, filePath));
    const workspaceRoots = [...this.workspaceWatchers.keys()].filter((root) => isPathWithin(fromPath, root));
    for (const filePath of filePaths) this._unwatchFile(filePath);
    for (const root of workspaceRoots) this._unwatchWorkspace(root);

    return (toPath = fromPath) => {
      for (const filePath of filePaths) this.watchFile(path.join(toPath, path.relative(fromPath, filePath)));
      for (const root of workspaceRoots) this.watchWorkspace(path.join(toPath, path.relative(fromPath, root)));
    };
  }

  async start() {
    if (this.server) return this;

    const webDistDir = path.join(this.pluginRoot, 'web', 'dist');
    const markpilotRendererDir = path.join(this.hub.markpilotRoot, 'renderer-cm6');

    this.server = http.createServer(async (req, res) => {
      try {
        if (req.method === 'OPTIONS') {
          res.writeHead(204, {
            'Access-Control-Allow-Origin': '*',
            'Access-Control-Allow-Methods': 'GET, POST, PUT, OPTIONS',
            'Access-Control-Allow-Headers': 'Content-Type',
          });
          res.end();
          return;
        }

        const parsedUrl = new URL(req.url || '/', 'http://127.0.0.1');
        if (parsedUrl.pathname === '/healthz') {
          sendJson(res, 200, { ok: true, service: 'markpilot-studio-daemon' });
          return;
        }
        if (parsedUrl.pathname === '/favicon.ico') {
          res.writeHead(204);
          res.end();
          return;
        }

        const prefix = `/s/${this.token}/`;
        if (!parsedUrl.pathname.startsWith(prefix)) {
          res.writeHead(403, { 'Content-Type': 'text/plain; charset=utf-8' });
          res.end('Forbidden: invalid capability token');
          return;
        }

        const subPath = parsedUrl.pathname.slice(prefix.length);

        // 1. Untouched MarkPilot CM6 renderer static files
        if (subPath.startsWith('markpilot/renderer-cm6/')) {
          const rel = subPath.slice('markpilot/renderer-cm6/'.length);
          await serveStaticFile(res, markpilotRendererDir, rel || 'index.html');
          return;
        }

        // 2. MarkPilot relative image route (`/s/<token>/markpilot/img/<encodedDir>/...`)
        if (subPath.startsWith('markpilot/img/')) {
          const tail = subPath.slice('markpilot/img/'.length);
          await serveMarkpilotImage(res, tail);
          return;
        }

        // 3.MarkPilot core.json manifest
        if (subPath === 'markpilot/core.json') {
          await serveStaticFile(res, this.hub.markpilotRoot, 'core.json');
          return;
        }

        // 4. Unified Studio Workbench static bundle
        if (subPath === 'workbench' || subPath === 'workbench/' || subPath.startsWith('workbench/')) {
          const rel = subPath.replace(/^workbench\/?/, '') || 'index.html';
          await serveStaticFile(res, webDistDir, rel);
          return;
        }

        // 5. Media HTTP 206 Range streaming
        if (subPath === 'api/media/stream') {
          const filePath = parsedUrl.searchParams.get('path');
          if (!filePath) {
            res.writeHead(400, { 'Content-Type': 'text/plain; charset=utf-8' });
            res.end('Missing path parameter');
            return;
          }
          await streamMediaHttp(req, res, canonicalizePath(filePath));
          return;
        }

        // 6. JSON API endpoints
        if (subPath.startsWith('api/')) {
          await this._handleApi(req, res, subPath.slice(4), parsedUrl);
          return;
        }

        res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
        res.end('Not found');
      } catch (err) {
        if (res.headersSent || res.destroyed) {
          res.destroy();
          return;
        }
        sendJson(res, ERROR_STATUS[err?.code] || 500, {
          ok: false,
          error: String(err?.message || err),
          code: err?.code || 'STUDIO_INTERNAL_ERROR',
          currentRevision: err?.currentRevision,
          expectedRevision: err?.expectedRevision,
        });
      }
    });

    this.wss = new WebSocketServer({ noServer: true });
    this.server.on('upgrade', (req, socket, head) => {
      try {
        const parsed = new URL(req.url || '/', 'http://127.0.0.1');
        if (parsed.pathname !== `/s/${this.token}/ws`) {
          socket.write('HTTP/1.1 403 Forbidden\r\n\r\n');
          socket.destroy();
          return;
        }
        this.wss.handleUpgrade(req, socket, head, (ws) => {
          this.wsClients.add(ws);
          ws.on('close', () => this.wsClients.delete(ws));
          ws.on('message', (raw) => {
            try {
              const msg = JSON.parse(raw.toString('utf8'));
              if (msg?.type === 'ping') {
                ws.send(JSON.stringify({ type: 'pong', at: Date.now() }));
              }
            } catch {
              // ignore
            }
          });
          ws.send(JSON.stringify({ type: 'connected', defaultWorkspace: this.defaultWorkspace }));
        });
      } catch {
        socket.destroy();
      }
    });

    this.unsubscribeHub = this.hub.onBroadcast((event) => {
      const payload = JSON.stringify(event);
      for (const ws of this.wsClients) {
        if (ws.readyState === 1) {
          try { ws.send(payload); } catch {}
        }
      }
    });

    await new Promise((resolve, reject) => {
      this.server.once('error', reject);
      this.server.listen(this.preferredPort, '127.0.0.1', () => {
        this.port = this.server.address().port;
        resolve();
      });
    });

    this.watchWorkspace(this.defaultWorkspace);
    return this;
  }

  async _handleApi(req, res, route, parsedUrl) {
    const params = parsedUrl.searchParams;
    // Workspace tree & recent files
    if (route === 'workspace/tree' && req.method === 'GET') {
      const wsRoot = params.get('root') || this.defaultWorkspace;
      this.watchWorkspace(wsRoot);
      const options = ['category', 'query', 'includeHidden', 'maxFiles'].some((key) => params.has(key))
        ? {
            category: params.get('category'), query: params.get('query'),
            includeHidden: queryFlag(params.get('includeHidden')), maxFiles: params.get('maxFiles') ?? 600,
          }
        : undefined;
      const tree = await scanWorkspaceFiles(wsRoot, options);
      const recent = this.hub.listRecentFiles(20);
      const savedState = this.hub.loadWorkspaceState(wsRoot);
      sendJson(res, 200, { ok: true, ...tree, recent, savedState });
      return;
    }

    if (route === 'workspace/state' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const wsRoot = body.workspaceRoot || this.defaultWorkspace;
      this.hub.saveWorkspaceState(wsRoot, body.state || {});
      sendJson(res, 200, { ok: true });
      return;
    }

    if (route === 'workspace/search' && ['GET', 'POST'].includes(req.method)) {
      const options = req.method === 'GET' ? Object.fromEntries(params) : await readJsonBody(req);
      const root = canonicalizePath(requirePath(options.root ?? options.workspaceRoot ?? this.defaultWorkspace, 'workspaceRoot'));
      this.watchWorkspace(root);
      const hits = await searchWorkspaceContent(root, {
        query: options.query,
        caseSensitive: queryFlag(options.caseSensitive),
        regex: queryFlag(options.regex),
        categories: options.categories ?? options.category,
        maxResults: options.maxResults,
      });
      sendJson(res, 200, { ok: true, workspaceRoot: root, hits });
      return;
    }

    if (route === 'fs/stat' && req.method === 'GET') {
      const filePath = canonicalizePath(requirePath(params.get('path'), 'path'));
      sendJson(res, 200, { ok: true, ...(await this._statPath(filePath)) });
      return;
    }

    if (route === 'fs/download' && req.method === 'GET') {
      await downloadFile(res, canonicalizePath(requirePath(params.get('path'), 'path')));
      return;
    }

    if (route === 'fs/mkdir' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const dirPath = canonicalizePath(requirePath(body.dirPath, 'dirPath'));
      await this.hub.withFileLock(dirPath, async () => {
        await fsp.mkdir(dirPath, { recursive: true });
        this.watchWorkspace(this.defaultWorkspace);
        this.hub.broadcast({ type: 'fs-changed', action: 'mkdir', dirPath });
      });
      sendJson(res, 200, { ok: true, dirPath });
      return;
    }

    if (route === 'fs/rename' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const fromPath = entryPath(body.fromPath, 'fromPath');
      const toPath = entryPath(body.toPath, 'toPath');
      await this._renamePath(fromPath, toPath, body.overwrite === true);
      sendJson(res, 200, { ok: true, fromPath, toPath });
      return;
    }

    if (route === 'fs/delete' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const targetPath = entryPath(body.targetPath, 'targetPath');
      await this._deletePath(targetPath, body.recursive === true);
      sendJson(res, 200, { ok: true, targetPath });
      return;
    }

    if (route === 'fs/duplicate' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const filePath = canonicalizePath(requirePath(body.filePath));
      const target = body.targetPath == null ? null : entryPath(body.targetPath, 'targetPath');
      const copyPath = await this._duplicateFile(filePath, target);
      sendJson(res, 200, { ok: true, filePath, copyPath });
      return;
    }

    // Create a brand-new file (.md, .xlsx, .docx, .pptx, .py, .txt, etc.)
    if (route === 'fs/create' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const target = canonicalizePath(requirePath(body.filePath));
      await this.hub.withFileLock(target, async () => {
        if (fs.existsSync(target) && !body.overwrite) {
          sendJson(res, 409, { ok: false, error: `File already exists: ${target}` });
          return;
        }
        const cat = detectFileCategory(target);
        if (cat === 'xlsx') {
          await applyAiSpreadsheetEdits({
            filePath: target,
            createIfMissing: true,
            table: {
              headers: ['项目 / Item', 'Q1', 'Q2', 'Q3', 'Q4', '年度合计'],
              rows: [
                ['核心业务收入', 120, 145, 168, 210, '=SUM(B2:E2)'],
                ['AI 插件订阅', 45, 72, 110, 160, '=SUM(B3:E3)'],
                ['总计 / Total', '=SUM(B2:B3)', '=SUM(C2:C3)', '=SUM(D2:D3)', '=SUM(E2:E3)', '=SUM(F2:F3)'],
              ],
            },
            columnWidths: { A: 20, B: 12, C: 12, D: 12, E: 12, F: 15 },
          });
        } else if (cat === 'docx') {
          await applyAiDocxEdits({
            filePath: target,
            createIfMissing: true,
            headerText: 'MarkPilot Studio · Collaborative Document',
            replaceAllBlocks: [
              { kind: 'paragraph', headingLevel: 1, text: path.basename(target, '.docx') },
              { kind: 'paragraph', text: '在此直接编辑分页 Word 文档，或选中任意段落让右侧反重力 AI 协同润色与扩写。' },
            ],
          });
        } else if (cat === 'pptx') {
          await applyAiPptxEdits({
            filePath: target,
            createIfMissing: true,
            replaceAllSlides: [
              {
                template: 'cover',
                title: path.basename(target, '.pptx'),
                subtitle: 'MarkPilot Studio for Antigravity · 人机协同演示文稿',
              },
            ],
          });
        } else if (cat === 'markdown') {
          const title = path.basename(target, path.extname(target));
          await writeFileAtomic(
            target,
            Buffer.from(`# ${title}\n\n在此输入 Markdown、公式 $E = mc^2$ 或选中文字点击「修改此处」与 AI 协同写作。\n`, 'utf8')
          );
        } else {
          await writeFileAtomic(target, Buffer.from(body.content || '', 'utf8'));
        }
        this.watchFile(target);
        this.watchWorkspace(this.defaultWorkspace);
        this.hub.broadcast({ type: 'fs-changed', action: 'create', filePath: target });
        this.hub.recordRecentFile(target, this.defaultWorkspace);
        sendJson(res, 200, { ok: true, filePath: target, category: cat });
      });
      return;
    }

    // Markdown open + LiveDocuments room join (supports untouched MarkPilot __dshmd v2)
    if (route === 'md/open' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const canon = canonicalizePath(body.filePath);
      const diskInfo = await this.hub.liveDocs.readDiskIdentity(canon);
      let liveTicket = null;
      let content = diskInfo.text;
      try {
        const joined = await this.hub.liveDocs.join(canon, diskInfo.text, diskInfo.diskHash, null);
        content = joined.text;
        liveTicket = {
          client: joined.client,
          epoch: joined.epoch,
          version: joined.version,
          savedVersion: joined.savedVersion,
          diskHash: joined.diskHash,
        };
      } catch {
        // Fallback to single-window disk mode if room busy
      }
      const sha = sha256Hex(normalizeLf(content).replace(/^\uFEFF/, ''));
      const revision = liveTicket
        ? `rev1:live:${liveTicket.epoch}:${liveTicket.version}:${sha}`
        : `rev1:disk:${Buffer.byteLength(content, 'utf8')}:${sha}`;

      this.watchFile(canon);
      this.hub.recordRecentFile(canon, this.defaultWorkspace);
      const rawDir = path.dirname(canon).replace(/\\/g, '/');
      const mpRootPath = process.platform === 'win32' ? rawDir : `Z:${rawDir}`;
      sendJson(res, 200, {
        ok: true,
        filePath: canon,
        rootPath: mpRootPath,
        content,
        diskHash: diskInfo.diskHash,
        revision,
        live: liveTicket,
      });
      return;
    }

    // MarkPilot LiveDocuments exchange / leave / save / refresh
    if (route === 'md/live' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const action = body.action;
      if (action === 'exchange') {
        const value = this.hub.liveDocs.exchange(body.client, body.request || {});
        sendJson(res, 200, { ok: true, value });
        return;
      }
      if (action === 'leave') {
        this.hub.liveDocs.leave(body.client);
        sendJson(res, 200, { ok: true });
        return;
      }
      if (action === 'refresh') {
        const value = await this.hub.liveDocs.refresh(body.client, body.epoch, body.options || {});
        sendJson(res, 200, { ok: true, value });
        return;
      }
      sendJson(res, 400, { ok: false, error: `Unknown live action: ${action}` });
      return;
    }

    if (route === 'md/save' && req.method === 'POST') {
      sendJson(res, 200, await this._saveText('markdown', await readJsonBody(req)));
      return;
    }

    if (route === 'md/structure' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const { filePath, authority, revision, text } = await this.hub.readMarkdownState(requirePath(body.filePath ?? body.path));
      sendJson(res, 200, { ok: true, filePath, authority, revision, structure: extractMarkdownStructure(text) });
      return;
    }

    if (route === 'md/edit' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const filePath = requirePath(body.filePath ?? body.path);
      const edited = await this.hub.applyMarkdownEdit({
        filePath,
        baseRevision: body.baseRevision,
        summary: typeof body.summary === 'string' ? body.summary : undefined,
        actor: typeof body.actor === 'string' ? body.actor : undefined,
        mutateText: (before) => {
          const next = applyMarkdownMutation(before, body.spec ?? body.mutation ?? body);
          this.suppressWatch(filePath);
          return next;
        },
      });
      this.watchFile(edited.filePath);
      sendJson(res, 200, edited);
      return;
    }

    if (route === 'md/themes' && req.method === 'GET') {
      sendJson(res, 200, { ok: true, themes: await this._listThemes() });
      return;
    }

    if (route === 'md/themes' && req.method === 'POST') {
      const theme = await this._saveTheme(await readJsonBody(req));
      sendJson(res, 200, { ok: true, theme });
      return;
    }

    // MarkPilot host-invoke helpers: read-file-base64 & export-pdf
    if (route === 'md/read-image-base64' && req.method === 'POST') {
      const body = await readJsonBody(req);
      let rawImg = String(body.path || '');
      if (/^file:/i.test(rawImg)) {
        try {
          rawImg = fileURLToPath(rawImg);
        } catch {
          rawImg = decodeURIComponent(rawImg.replace(/^file:\/\/\/?/i, process.platform === 'win32' ? '' : '/'));
        }
      }
      if (process.platform !== 'win32' && /^[\\/]?Z:\//i.test(rawImg)) {
        rawImg = rawImg.replace(/^[\\/]?Z:/i, '');
      }
      const imgPath = canonicalizePath(rawImg);
      const ext = path.extname(imgPath).toLowerCase();
      if (!IMAGE_EXTS.has(ext)) {
        sendJson(res, 403, { ok: false, error: 'Unsupported image format' });
        return;
      }
      const bytes = await fsp.readFile(imgPath);
      sendJson(res, 200, {
        ok: true,
        base64: bytes.toString('base64'),
        mime: STATIC_MIMES[ext] || 'image/png',
        bytes: bytes.length,
      });
      return;
    }

    if (route === 'md/paste-image' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const mdPath = canonicalizePath(body.markdownPath);
      const assetsDir = path.join(path.dirname(mdPath), 'assets');
      await fsp.mkdir(assetsDir, { recursive: true });
      const ext = body.mime === 'image/jpeg' ? '.jpg' : body.mime === 'image/webp' ? '.webp' : '.png';
      const fileName = `img-${Date.now()}-${crypto.randomBytes(2).toString('hex')}${ext}`;
      const fullPath = path.join(assetsDir, fileName);
      const buf = Buffer.from(String(body.base64 || ''), 'base64');
      await writeFileAtomic(fullPath, buf);
      sendJson(res, 200, {
        ok: true,
        outputPath: fullPath,
        relativePath: `assets/${fileName}`,
        markdownSnippet: `![](assets/${fileName})`,
      });
      return;
    }

    if (route === 'pdf/export' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const rendered = await this.hub.pdfExport.renderPdf({
        html: body.html,
        name: body.name || body.title || 'MarkPilot',
        jobId: body.jobId,
      });
      if (!rendered.ok) {
        sendJson(res, 500, rendered);
        return;
      }
      const targetDir = body.markdownPath
        ? path.dirname(canonicalizePath(body.markdownPath))
        : this.defaultWorkspace;
      const outPath = body.outputPath
        ? canonicalizePath(body.outputPath)
        : path.join(targetDir, rendered.name);
      await writeFileAtomic(outPath, rendered.pdf);
      sendJson(res, 200, {
        ok: true,
        outputPath: outPath,
        name: rendered.name,
        bytes: rendered.bytes,
        pages: rendered.pages,
        ms: rendered.ms,
      });
      return;
    }

    if (route === 'pdf/cancel' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const canceled = this.hub.pdfExport.cancelPdf(body.jobId);
      sendJson(res, 200, { ok: true, canceled });
      return;
    }

    // Code & Text open / save
    if (route === 'code/open' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const { filePath, text, revision, encoding, eol, bom } = await this.hub.readTextDocument(requirePath(body.filePath));
      this.watchFile(filePath);
      this.hub.recordRecentFile(filePath, this.defaultWorkspace);
      sendJson(res, 200, {
        ok: true,
        filePath,
        ext: path.extname(filePath).toLowerCase(),
        content: text,
        revision,
        encoding,
        eol,
        bom,
      });
      return;
    }

    if (route === 'code/save' && req.method === 'POST') {
      sendJson(res, 200, await this._saveText('code', await readJsonBody(req)));
      return;
    }

    if (req.method === 'POST' && ['xlsx/save', 'docx/save', 'pptx/save'].includes(route)) {
      sendJson(res, 200, await this._saveOffice(route.split('/')[0], await readJsonBody(req)));
      return;
    }

    // Spreadsheet (.xlsx / .csv / .tsv) open & save
    if (route === 'xlsx/open' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const data = await readSpreadsheet(body.filePath, { sheet: body.sheet, range: body.range, maxRows: body.maxRows });
      this.watchFile(data.filePath);
      this.hub.recordRecentFile(data.filePath, this.defaultWorkspace);
      sendJson(res, 200, {
        ok: true,
        filePath: data.filePath,
        format: data.format,
        revision: data.revision,
        univerData: data.univerData,
        preview: data.preview,
      });
      return;
    }

    // Word (.docx) open & save
    if (route === 'docx/open' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const data = await readDocx(body.filePath);
      this.watchFile(data.filePath);
      this.hub.recordRecentFile(data.filePath, this.defaultWorkspace);
      sendJson(res, 200, {
        ok: true,
        filePath: data.filePath,
        revision: data.revision,
        headerText: data.headerText,
        footerText: data.footerText,
        blocks: data.blocks,
        outline: data.outline,
        canvasData: data.canvasData,
        preview: data.preview,
      });
      return;
    }

    // PowerPoint (.pptx) open & save
    if (route === 'pptx/open' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const data = await readPptx(body.filePath);
      this.watchFile(data.filePath);
      this.hub.recordRecentFile(data.filePath, this.defaultWorkspace);
      sendJson(res, 200, {
        ok: true,
        filePath: data.filePath,
        revision: data.revision,
        deck: data.deck,
        preview: data.preview,
      });
      return;
    }

    if (route === 'convert/md-to-docx' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const outputPath = canonicalizePath(requirePath(body.outputPath, 'outputPath'));
      const markdownPath = body.markdownPath == null ? undefined : canonicalizePath(requirePath(body.markdownPath, 'markdownPath'));
      const result = await this.hub.withFileLocks([outputPath, ...(markdownPath ? [markdownPath] : [])],
        () => convertMarkdownToDocx({ ...body, markdownPath, outputPath }));
      sendJson(res, 200, { ok: true, ...result });
      return;
    }

    if (route === 'convert/docx-to-md' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const docxPath = canonicalizePath(requirePath(body.docxPath, 'docxPath'));
      const outputPath = body.outputPath == null ? undefined : canonicalizePath(requirePath(body.outputPath, 'outputPath'));
      const result = await this.hub.withFileLocks([docxPath, ...(outputPath ? [outputPath] : [])],
        () => convertDocxToMarkdown({ ...body, docxPath, outputPath }));
      sendJson(res, 200, { ok: true, ...result });
      return;
    }

    if (route === 'convert/xlsx-to-md' && req.method === 'POST') {
      sendJson(res, 200, { ok: true, ...await convertSpreadsheetToMarkdown(await readJsonBody(req)) });
      return;
    }

    // Video / Audio metadata, frame capture -> Markdown, and FFmpeg AI clipping
    if (route === 'media/info' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const canon = canonicalizePath(body.filePath);
      const info = await probeMedia(canon);
      const subtitles = await findSidecarSubtitles(canon);
      this.hub.recordRecentFile(canon, this.defaultWorkspace);
      sendJson(res, 200, {
        ok: true,
        ...info,
        streamUrl: `${this.baseUrl}/api/media/stream?path=${encodeURIComponent(canon)}`,
        subtitles,
      });
      return;
    }

    if (route === 'media/capture-frame' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const result = await captureVideoFrame({
        videoPath: canonicalizePath(body.videoPath),
        timeSeconds: body.timeSeconds,
        targetMarkdownPath: body.targetMarkdownPath || '',
        outputDir: body.outputDir || '',
      });
      sendJson(res, 200, result);
      return;
    }

    if (route === 'media/clip' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const result = await clipVideoSegment({
        videoPath: canonicalizePath(body.videoPath),
        startSeconds: body.startSeconds,
        endSeconds: body.endSeconds,
        outputDir: body.outputDir || '',
      });
      sendJson(res, 200, result);
      return;
    }

    if (route === 'media/waveform' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const filePath = requirePath(body.filePath ?? body.path);
      const cacheDir = await mediaCacheDir(this.hub.dataDir, true);
      sendJson(res, 200, { ok: true, ...await extractAudioWaveform(filePath, { buckets: body.buckets, cacheDir }) });
      return;
    }

    if (route === 'media/thumbnails' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const filePath = requirePath(body.filePath ?? body.path ?? body.videoPath);
      const cacheDir = await mediaCacheDir(this.hub.dataDir, true);
      const { frames } = await extractMediaThumbnails(filePath, { count: body.count, width: body.width, cacheDir });
      sendJson(res, 200, { ok: true, frames: frames.map((frame) => ({ ...frame, url: this.baseUrl + frame.url })) });
      return;
    }

    if (route === 'media/thumb-file' && ['GET', 'HEAD'].includes(req.method)) {
      await serveThumbnail(req, res, await mediaCacheDir(this.hub.dataDir), params.get('file'));
      return;
    }

    if (route === 'media/subtitles' && req.method === 'GET') {
      const filePath = subtitleFile(params.get('path'));
      const bytes = await fsp.readFile(filePath);
      sendJson(res, 200, {
        ok: true, filePath, format: path.extname(filePath).slice(1).toLowerCase(),
        cues: await parseSubtitles(bytes), revision: makeRevision('subtitles', bytes),
      });
      return;
    }

    if (route === 'media/subtitles' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const filePath = subtitleFile(body.filePath ?? body.path);
      const result = await this.hub.withFileLock(filePath, async () => {
        if (body.baseRevision) {
          const revision = await ifExists(() => rawRevision(filePath, 'subtitles'));
          assertBaseRevision(filePath, body.baseRevision, revision ?? missingRevision('subtitles'), true);
        }
        return writeSubtitles(filePath, body.cues, body.format);
      });
      sendJson(res, 200, { ok: true, ...result });
      return;
    }

    // Unified Multi-Round Diff Ledger & 1-Click Rollback
    if (route === 'diff/list' && req.method === 'GET') {
      const filePath = parsedUrl.searchParams.get('path') || null;
      const diffs = this.hub.listDiffs(filePath, 40);
      sendJson(res, 200, { ok: true, diffs });
      return;
    }

    if (route === 'diff/detail' && req.method === 'GET') {
      const id = parsedUrl.searchParams.get('id');
      const detail = this.hub.getDiffDetail(id);
      if (!detail) {
        sendJson(res, 404, { ok: false, error: 'Diff record not found' });
        return;
      }
      sendJson(res, 200, { ok: true, detail });
      return;
    }

    if (route === 'diff/rollback' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const rolled = await this.hub.rollbackDiff(body.id, { force: body.force === true });
      sendJson(res, 200, rolled);
      return;
    }

    if (route === 'diff/redo' && req.method === 'POST') {
      const body = await readJsonBody(req);
      sendJson(res, 200, await this.hub.redoDiff(body.id, { force: body.force === true }));
      return;
    }

    if (route === 'annotations/list' && req.method === 'GET') {
      const annotations = this.hub.listAnnotations(params.get('path'), params.get('workspacePath') ?? params.get('root'));
      sendJson(res, 200, { ok: true, annotations });
      return;
    }

    if (route === 'annotations/upsert' && req.method === 'POST') {
      const annotation = this.hub.upsertAnnotation(await readJsonBody(req));
      sendJson(res, 200, { ok: true, annotation });
      return;
    }

    if (route === 'annotations/delete' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const annotation = this.hub.deleteAnnotation(body.id);
      sendJson(res, 200, { ok: true, deleted: annotation !== null, annotation });
      return;
    }

    sendJson(res, 404, { ok: false, error: `Unknown API route: ${route}` });
  }

  async _statPath(filePath) {
    const stat = await ifExists(() => fsp.stat(filePath));
    const category = stat?.isDirectory() ? 'directory' : detectFileCategory(filePath);
    let revision = null;
    if (stat?.isFile()) {
      try {
        if (category === 'markdown') revision = (await this.hub.readMarkdownState(filePath)).revision;
        else if (category === 'code') revision = (await this.hub.readTextDocument(filePath)).revision;
        else revision = await rawRevision(filePath, category);
      } catch (error) {
        if (error.code !== 'MP_BINARY' && error.code !== 'MP_ENCODING') throw error;
        revision = await rawRevision(filePath, category === 'markdown' ? 'disk' : category);
      }
    }
    return {
      filePath, exists: stat !== null, size: stat?.size ?? null, mtimeMs: stat?.mtimeMs ?? null,
      category, revision, isFile: stat?.isFile() ?? false, isDirectory: stat?.isDirectory() ?? false,
    };
  }

  async _renamePath(fromPath, toPath, overwrite) {
    return this.hub.withFileLocks([fromPath, toPath], async () => {
      if (fromPath === path.parse(fromPath).root || toPath === path.parse(toPath).root) {
        throw studioError('STUDIO_BAD_REQUEST', 'A filesystem root cannot be renamed or replaced.');
      }
      const source = await fsp.lstat(fromPath);
      if (fromPath === toPath) return;
      if (source.isDirectory() && isPathWithin(fromPath, toPath) && path.relative(fromPath, toPath)) {
        throw studioError('STUDIO_BAD_REQUEST', 'A directory cannot be moved into itself.');
      }
      const destination = await ifExists(() => fsp.lstat(toPath));
      const sameEntry = destination && destination.ino === source.ino && destination.dev === source.dev;
      if (destination && !overwrite) {
        const changesCase = sameEntry && fromPath.toLowerCase() === toPath.toLowerCase() &&
          !(await fsp.readdir(path.dirname(toPath))).includes(path.basename(toPath));
        if (!changesCase) throw studioError('EEXIST', `Path already exists: ${toPath}`);
      }
      const replacesDirectory = destination?.isDirectory() && !sameEntry;
      if (replacesDirectory && (await fsp.readdir(toPath)).length > 0) {
        throw studioError('ENOTEMPTY', `Directory is not empty: ${toPath}`);
      }

      const windows = process.platform === 'win32';
      const removeDestination = windows && replacesDirectory && source.isDirectory();
      const resumeSource = windows ? this._closeWatchers(fromPath) : null;
      const resumeDestination = removeDestination ? this._closeWatchers(toPath) : null;
      let removedDestination = false;
      let renamed = false;
      try {
        // Windows can replace files in rename, but requires an empty directory to be removed first.
        // Keep the removal and rename synchronous so requests cannot reopen watchers between them.
        if (removeDestination) {
          fs.rmdirSync(toPath);
          removedDestination = true;
        }
        this.hub.renamePath(fromPath, toPath);
        renamed = true;
      } catch (error) {
        if (removedDestination) {
          try {
            fs.mkdirSync(toPath, { mode: destination.mode });
          } catch (restoreError) {
            if (restoreError.code !== 'EEXIST') error.message += ` Could not restore ${toPath}: ${restoreError.message}`;
          }
        }
        throw error;
      } finally {
        resumeSource?.(renamed ? toPath : fromPath);
        resumeDestination?.();
      }
      if (!resumeSource) this._closeWatchers(fromPath)(toPath);
      if (isPathWithin(fromPath, this.defaultWorkspace)) {
        this.defaultWorkspace = path.join(toPath, path.relative(fromPath, this.defaultWorkspace));
        this.watchWorkspace(this.defaultWorkspace);
      }
      this.hub.broadcast({ type: 'fs-changed', action: 'rename', fromPath, toPath });
    }, { subtree: true });
  }

  async _deletePath(targetPath, recursive) {
    return this.hub.withFileLocks([targetPath], async () => {
      const protectedRoots = [this.defaultWorkspace, ...this.workspaceWatchers.keys()];
      const comparable = (value) => process.platform === 'darwin' ? value.toLowerCase() : value;
      if (targetPath === path.parse(targetPath).root || protectedRoots.some((root) => isPathWithin(comparable(targetPath), comparable(root)))) {
        throw studioError('STUDIO_BAD_REQUEST', 'A workspace root or its parent cannot be deleted.');
      }
      const stat = await fsp.lstat(targetPath);
      if (!stat.isDirectory()) await fsp.unlink(targetPath);
      else if (recursive) await fsp.rm(targetPath, { recursive: true });
      else await fsp.rmdir(targetPath);
      this._closeWatchers(targetPath);
      this.hub.broadcast({ type: 'fs-changed', action: 'delete', targetPath });
    }, { subtree: true });
  }

  async _duplicateFile(filePath, targetPath) {
    const { dir, name, ext } = path.parse(filePath);
    for (let copy = 1; ; copy++) {
      const suffix = copy === 1 ? '-copy' : `-copy-${copy}`;
      const copyPath = targetPath ?? path.join(dir, name + suffix + ext);
      try {
        return await this.hub.withFileLocks([filePath, copyPath], async () => {
          if (!(await fsp.stat(filePath)).isFile()) throw studioError('STUDIO_BAD_REQUEST', 'Only files can be duplicated.');
          await fsp.copyFile(filePath, copyPath, fs.constants.COPYFILE_EXCL);
          this.hub.broadcast({ type: 'fs-changed', action: 'duplicate', filePath, copyPath });
          return copyPath;
        });
      } catch (error) {
        if (targetPath || error.code !== 'EEXIST') throw error;
      }
    }
  }

  _recordSave(body, fileKind, before, after) {
    if (body.recordDiff !== true) return {};
    const diff = this.hub.recordDiff({
      filePath: after.filePath,
      fileKind,
      actor: 'user',
      summary: typeof body.summary === 'string' ? body.summary : `Saved ${path.basename(after.filePath)}`,
      baseRevision: before?.revision ?? missingRevision(fileKind === 'markdown' ? 'disk' : fileKind),
      resultRevision: after.revision,
      beforeBytes: before?.rawBytes ?? Buffer.alloc(0),
      afterBytes: after.rawBytes,
      beforePreview: before?.preview ?? before?.text ?? '',
      afterPreview: after.preview ?? after.text,
    });
    return { diffId: diff.id };
  }

  async _saveText(fileKind, body) {
    const filePath = canonicalizePath(requirePath(body.filePath));
    return this.hub.withFileLock(filePath, async () => {
      const markdown = fileKind === 'markdown';
      const kind = markdown ? 'disk' : fileKind;
      const capture = body.baseRevision || body.recordDiff === true;
      const before = capture ? await ifExists(() => this.hub.readTextDocument(filePath, kind)) : null;
      if (body.baseRevision) {
        const state = markdown ? await ifExists(() => this.hub.readMarkdownState(filePath)) : before;
        const priorDiskRevision = state?.rawBytes && makeRevision('disk', state.rawBytes);
        if (body.baseRevision !== priorDiskRevision) {
          assertBaseRevision(filePath, body.baseRevision, state?.revision ?? missingRevision(kind), true);
        }
      }

      const text = normalizeLf(body.content ?? '');
      let written;
      const persist = async () => {
        this.suppressWatch(filePath);
        written = await this.hub.writeTextDocument(filePath, text, {
          kind,
          expectedBytes: capture ? before?.rawBytes ?? null : undefined,
          expectedRevision: before?.revision ?? missingRevision(kind),
        });
        return { ok: true, writtenDiskHash: sha256Hex(written.rawBytes) };
      };

      let saved;
      const hasTicket = markdown && body.client && body.epoch && Number.isSafeInteger(body.version);
      if (hasTicket) {
        try {
          saved = await this.hub.liveDocs.save(body.client, { epoch: body.epoch, version: body.version, text }, persist);
        } catch (error) {
          const drifted = ['MP_LIVE_SESSION', 'MP_LIVE_STALE', 'MP_FILE_CONFLICT', 'MP_FILE_MISSING'].includes(error.code);
          if (written || body.baseRevision || !drifted) throw error;
          // Older clients can fall back to a disk save when their room ticket drifts.
        }
      }
      if (!written) {
        if (markdown && !hasTicket) {
          try {
            await this.hub.liveDocs.external(filePath, persist);
          } catch (error) {
            if (written || body.baseRevision || error.code !== 'MP_FILE_CONFLICT') throw error;
            await persist();
          }
        } else {
          await persist();
        }
      }

      const revision = saved
        ? `rev1:live:${saved.epoch}:${saved.liveVersion}:${written.sha256}`
        : written.revision;
      const diff = this._recordSave(body, fileKind, before, { ...written, revision });
      return {
        ok: true, filePath, revision,
        ...(saved && { savedVersion: saved.savedVersion, diskHash: saved.diskHash }),
        ...diff,
      };
    });
  }

  async _saveOffice(fileKind, body) {
    const filePath = canonicalizePath(requirePath(body.filePath));
    return this.hub.withFileLock(filePath, async () => {
      const read = OFFICE_READERS[fileKind];
      const record = body.recordDiff === true;
      const before = record ? await ifExists(() => read(filePath)) : null;
      if (body.baseRevision) {
        const current = record ? before?.revision : await ifExists(() => rawRevision(filePath, fileKind));
        assertBaseRevision(filePath, body.baseRevision, current ?? missingRevision(fileKind), true);
      }
      this.suppressWatch(filePath);
      let saved;
      if (fileKind === 'xlsx') {
        saved = await writeSpreadsheetFromUniver(filePath, body.univerData);
      } else if (fileKind === 'docx') {
        const blocks = Array.isArray(body.blocks) ? body.blocks : canvasEditorDataToBlocks(body.canvasData);
        saved = await writeDocxBlocks(filePath, blocks, { headerText: body.headerText, footerText: body.footerText });
      } else {
        saved = await writePptxDeck(filePath, body.deck);
      }
      const refreshed = record || fileKind === 'docx' ? await read(filePath) : null;
      const diff = this._recordSave(body, fileKind, before, {
        filePath, revision: saved.revision, rawBytes: saved.bytes, preview: refreshed?.preview,
      });
      return {
        ok: true, filePath, revision: saved.revision,
        ...(fileKind === 'docx' ? { outline: refreshed.outline, blocks: refreshed.blocks } : { bytes: saved.bytes.length }),
        ...diff,
      };
    });
  }

  async _listThemes() {
    const root = this.hub.markpilotRoot;
    const dirs = [
      [path.join(root, 'themes'), 'upstream'],
      [path.join(root, 'renderer-cm6', 'themes'), 'upstream'],
      [path.join(root, 'renderer-cm6', 'cm6', 'themes'), 'upstream'],
      [path.join(this.hub.dataDir, 'themes'), 'custom'],
    ];
    const themes = [];
    for (const [dir, source] of dirs) {
      const entries = await ifExists(() => fsp.readdir(dir, { withFileTypes: true }));
      for (const entry of entries ?? []) {
        const ext = path.extname(entry.name);
        if (!entry.isFile() || ext.toLowerCase() !== '.css') continue;
        const filePath = path.join(dir, entry.name);
        const css = await ifExists(() => fsp.readFile(filePath, 'utf8'));
        if (css != null) themes.push({ name: path.basename(entry.name, ext), fileName: entry.name, filePath, css, source });
      }
    }
    return themes.sort((a, b) => a.name.localeCompare(b.name) || a.source.localeCompare(b.source));
  }

  async _saveTheme(body) {
    const name = String(body.name ?? body.fileName ?? '').trim().replace(/\.css$/i, '');
    const css = body.css ?? body.content;
    if (!name || name === '.' || name === '..' || /[\\/:*?"<>|\x00-\x1f]/.test(name) || typeof css !== 'string') {
      throw studioError('STUDIO_BAD_REQUEST', 'A safe theme name and CSS string are required.');
    }
    const fileName = `${name}.css`;
    const filePath = path.join(this.hub.dataDir, 'themes', fileName);
    await this.hub.withFileLock(filePath, () => writeFileAtomic(filePath, Buffer.from(css, 'utf8')));
    return { name, fileName, filePath, css, source: 'custom' };
  }

  async stop() {
    for (const filePath of this.fileWatchers.keys()) this._unwatchFile(filePath);
    for (const root of this.workspaceWatchers.keys()) this._unwatchWorkspace(root);
    if (this.unsubscribeHub) this.unsubscribeHub();
    for (const ws of this.wsClients) {
      try { ws.close(); } catch {}
    }
    if (this.server) {
      await new Promise((resolve) => this.server.close(() => resolve()));
      this.server = null;
    }
  }
}
