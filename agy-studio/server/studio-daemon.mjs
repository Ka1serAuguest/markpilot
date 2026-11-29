import http from 'node:http';
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { WebSocketServer } from 'ws';
import {
  canonicalizePath,
  detectFileCategory,
  makeRevision,
  normalizeLf,
  sha256Hex,
  writeFileAtomic,
} from './live-hub.mjs';
import { readSpreadsheet, writeSpreadsheetFromUniver, applyAiSpreadsheetEdits } from './office-xlsx.mjs';
import { readDocx, writeDocxBlocks, canvasEditorDataToBlocks, applyAiDocxEdits } from './office-docx.mjs';
import { readPptx, writePptxDeck, applyAiPptxEdits } from './office-pptx.mjs';
import { probeMedia, streamMediaHttp, captureVideoFrame, clipVideoSegment, findSidecarSubtitles } from './media-tools.mjs';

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
const IGNORED_DIRS = new Set([
  'node_modules',
  '.git',
  '.hg',
  '.svn',
  'dist',
  'build',
  '.next',
  '.venv',
  'venv',
  '__pycache__',
  '.perf',
  '.mp-verify',
  '.studio-data',
  'vendor',
]);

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
      throw new Error(`Request body exceeds ${maxBytes} bytes`);
    }
    chunks.push(chunk);
  }
  const raw = Buffer.concat(chunks).toString('utf8');
  return raw ? JSON.parse(raw) : {};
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

export async function scanWorkspaceFiles(rootDir, maxFiles = 600) {
  const absRoot = canonicalizePath(rootDir);
  const results = [];

  async function walk(dir, depth) {
    if (depth > 5 || results.length >= maxFiles) return;
    let entries;
    try {
      entries = await fsp.readdir(dir, { withFileTypes: true });
    } catch {
      return;
    }
    entries.sort((a, b) => {
      if (a.isDirectory() !== b.isDirectory()) return a.isDirectory() ? -1 : 1;
      return a.name.localeCompare(b.name, 'zh-CN');
    });

    for (const entry of entries) {
      if (results.length >= maxFiles) break;
      if (entry.name.startsWith('.') && entry.name !== '.env.example') continue;
      const full = path.join(dir, entry.name);
      if (entry.isDirectory()) {
        if (IGNORED_DIRS.has(entry.name)) continue;
        await walk(full, depth + 1);
      } else if (entry.isFile()) {
        const ext = path.extname(entry.name).toLowerCase();
        if (['.exe', '.dll', '.so', '.dylib', '.asar', '.sqlite', '.sqlite-wal', '.sqlite-shm', '.lock'].includes(ext)) {
          continue;
        }
        let stat;
        try {
          stat = await fsp.stat(full);
        } catch {
          continue;
        }
        results.push({
          name: entry.name,
          filePath: full,
          relativePath: path.relative(absRoot, full).replace(/\\/g, '/'),
          category: detectFileCategory(full),
          bytes: stat.size,
          mtimeMs: Math.round(stat.mtimeMs),
        });
      }
    }
  }

  await walk(absRoot, 0);
  return {
    workspaceRoot: absRoot,
    files: results,
  };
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
    this.ignoreWatchUntil = new Map();
  }

  suppressWatch(filePath, durationMs = 1000) {
    const canon = canonicalizePath(filePath);
    this.ignoreWatchUntil.set(canon, Date.now() + durationMs);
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
      const watcher = fs.watch(canon, () => {
        if (Date.now() < (this.ignoreWatchUntil.get(canon) || 0)) return;
        if (debounce) clearTimeout(debounce);
        debounce = setTimeout(() => {
          this.hub.broadcast({
            type: 'disk-changed',
            filePath: canon,
            fileKind: detectFileCategory(canon),
            at: Date.now(),
          });
        }, 180);
      });
      watcher.on('error', () => {
        this.fileWatchers.delete(canon);
      });
      this.fileWatchers.set(canon, watcher);
    } catch {
      // ignore fs.watch platform edge cases
    }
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
        sendJson(res, 500, {
          ok: false,
          error: String(err?.message || err),
          code: err?.code || 'STUDIO_INTERNAL_ERROR',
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

    return this;
  }

  async _handleApi(req, res, route, parsedUrl) {
    // Workspace tree & recent files
    if (route === 'workspace/tree' && req.method === 'GET') {
      const wsRoot = parsedUrl.searchParams.get('root') || this.defaultWorkspace;
      const tree = await scanWorkspaceFiles(wsRoot);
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

    // Create a brand-new file (.md, .xlsx, .docx, .pptx, .py, .txt, etc.)
    if (route === 'fs/create' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const target = canonicalizePath(body.filePath);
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
      this.hub.recordRecentFile(target, this.defaultWorkspace);
      sendJson(res, 200, { ok: true, filePath: target, category: cat });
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
      const body = await readJsonBody(req);
      const canon = canonicalizePath(body.filePath);
      this.suppressWatch(canon);
      const text = normalizeLf(body.content ?? '');
      const outBytes = Buffer.from(text, 'utf8');

      if (body.client && body.epoch && Number.isSafeInteger(body.version)) {
        try {
          const saved = await this.hub.liveDocs.save(
            body.client,
            { epoch: body.epoch, version: body.version, text },
            async () => {
              await writeFileAtomic(canon, outBytes);
              const afterDisk = await this.hub.liveDocs.readDiskIdentity(canon);
              return { ok: true, writtenDiskHash: afterDisk.diskHash };
            }
          );
          const sha = sha256Hex(text.replace(/^\uFEFF/, ''));
          sendJson(res, 200, {
            ok: true,
            filePath: canon,
            revision: `rev1:live:${saved.epoch}:${saved.liveVersion}:${sha}`,
            savedVersion: saved.savedVersion,
            diskHash: saved.diskHash,
          });
          return;
        } catch {
          // If session drifted after external edit, fall through to atomic write
        }
      }

      await writeFileAtomic(canon, outBytes);
      const sha = sha256Hex(text.replace(/^\uFEFF/, ''));
      sendJson(res, 200, {
        ok: true,
        filePath: canon,
        revision: `rev1:disk:${outBytes.length}:${sha}`,
      });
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
      const canon = canonicalizePath(body.filePath);
      const raw = await fsp.readFile(canon);
      const content = normalizeLf(this.hub.textCodec.decodeDocument(raw, canon).text);
      const revision = makeRevision('code', content);
      this.watchFile(canon);
      this.hub.recordRecentFile(canon, this.defaultWorkspace);
      sendJson(res, 200, {
        ok: true,
        filePath: canon,
        ext: path.extname(canon).toLowerCase(),
        content,
        revision,
      });
      return;
    }

    if (route === 'code/save' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const canon = canonicalizePath(body.filePath);
      this.suppressWatch(canon);
      const content = normalizeLf(body.content ?? '');
      const outBytes = Buffer.from(content, 'utf8');
      await writeFileAtomic(canon, outBytes);
      const revision = makeRevision('code', content);
      sendJson(res, 200, { ok: true, filePath: canon, revision });
      return;
    }

    // Spreadsheet (.xlsx / .csv / .tsv) open & save
    if (route === 'xlsx/open' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const data = await readSpreadsheet(body.filePath);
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

    if (route === 'xlsx/save' && req.method === 'POST') {
      const body = await readJsonBody(req);
      this.suppressWatch(body.filePath);
      const saved = await writeSpreadsheetFromUniver(body.filePath, body.univerData);
      sendJson(res, 200, {
        ok: true,
        filePath: canonicalizePath(body.filePath),
        revision: saved.revision,
        bytes: saved.bytes.length,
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

    if (route === 'docx/save' && req.method === 'POST') {
      const body = await readJsonBody(req);
      this.suppressWatch(body.filePath);
      const blocks = Array.isArray(body.blocks)
        ? body.blocks
        : canvasEditorDataToBlocks(body.canvasData);
      const saved = await writeDocxBlocks(body.filePath, blocks, {
        headerText: body.headerText,
        footerText: body.footerText,
      });
      const refreshed = await readDocx(body.filePath);
      sendJson(res, 200, {
        ok: true,
        filePath: refreshed.filePath,
        revision: saved.revision,
        outline: refreshed.outline,
        blocks: refreshed.blocks,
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

    if (route === 'pptx/save' && req.method === 'POST') {
      const body = await readJsonBody(req);
      this.suppressWatch(body.filePath);
      const saved = await writePptxDeck(body.filePath, body.deck);
      sendJson(res, 200, {
        ok: true,
        filePath: canonicalizePath(body.filePath),
        revision: saved.revision,
        bytes: saved.bytes.length,
      });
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
      const rolled = await this.hub.rollbackDiff(body.id);
      sendJson(res, 200, rolled);
      return;
    }

    sendJson(res, 404, { ok: false, error: `Unknown API route: ${route}` });
  }

  async stop() {
    for (const watcher of this.fileWatchers.values()) {
      try { watcher.close(); } catch {}
    }
    this.fileWatchers.clear();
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
