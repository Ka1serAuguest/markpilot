import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import crypto from 'node:crypto';
import { createRequire } from 'node:module';
import { DatabaseSync } from 'node:sqlite';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const requireCjs = createRequire(import.meta.url);

export function resolveMarkpilotRoot(pluginRoot) {
  const candidates = [
    path.join(pluginRoot, 'vendor', 'markpilot'),
    path.resolve(pluginRoot, '..', 'dsh-markdown-editor-typora'),
  ];
  for (const dir of candidates) {
    if (fs.existsSync(path.join(dir, 'core.json')) && fs.existsSync(path.join(dir, 'renderer-cm6', 'index.html'))) {
      return dir;
    }
  }
  throw new Error(`MarkPilot core directory not found. Checked: ${candidates.join(', ')}`);
}

export function sha256Hex(input) {
  const buf = Buffer.isBuffer(input) ? input : Buffer.from(String(input), 'utf8');
  return crypto.createHash('sha256').update(buf).digest('hex');
}

export function normalizeLf(text) {
  return String(text ?? '').replace(/\r\n?/g, '\n');
}

export function makeRevision(kind, bytesOrText) {
  const buf = Buffer.isBuffer(bytesOrText)
    ? bytesOrText
    : Buffer.from(normalizeLf(bytesOrText).replace(/^\uFEFF/, ''), 'utf8');
  return `rev1:${kind}:${buf.length}:${sha256Hex(buf)}`;
}

export function canonicalizePath(filePath) {
  const abs = path.resolve(String(filePath || ''));
  try {
    return fs.realpathSync(abs);
  } catch {
    return abs;
  }
}

export function fileKeyOf(filePath) {
  const canon = canonicalizePath(filePath);
  return process.platform === 'win32' ? canon.toLowerCase() : canon;
}

export function detectFileCategory(filePath) {
  const ext = path.extname(String(filePath || '')).toLowerCase();
  if (['.md', '.markdown', '.mdx'].includes(ext)) return 'markdown';
  if (['.xlsx', '.xls', '.csv', '.tsv'].includes(ext)) return 'xlsx';
  if (['.docx'].includes(ext)) return 'docx';
  if (['.pptx'].includes(ext)) return 'pptx';
  if (['.mp4', '.webm', '.mkv', '.mov', '.avi', '.m4v', '.mp3', '.wav', '.ogg', '.m4a', '.flac'].includes(ext)) {
    return 'media';
  }
  return 'code';
}

export class StudioHub {
  constructor({ pluginRoot, dataDir }) {
    this.pluginRoot = path.resolve(pluginRoot);
    this.dataDir = path.resolve(dataDir);
    fs.mkdirSync(this.dataDir, { recursive: true });

    this.markpilotRoot = resolveMarkpilotRoot(this.pluginRoot);
    const liveDir = path.join(this.dataDir, 'markpilot-live-v1');
    fs.mkdirSync(liveDir, { recursive: true });

    // Load untouched MarkPilot host modules
    this.liveModule = requireCjs(path.join(this.markpilotRoot, 'host', 'live-documents.js'));
    this.docStoreModule = requireCjs(path.join(this.markpilotRoot, 'host', 'document-store.js'));
    this.textCodec = requireCjs(path.join(this.markpilotRoot, 'host', 'text-codec.js'));
    this.pdfExport = requireCjs(path.join(this.markpilotRoot, 'lib', 'pdf-export.cjs'));

    this.liveDocs = new this.liveModule.LiveDocuments({
      directory: liveDir,
      untitledDraftIndex: true,
    });

    // Studio unified SQLite ledger (Diff history + Workspace state + Reading positions)
    this.ledgerPath = path.join(this.dataDir, 'studio-ledger.sqlite');
    this.db = new DatabaseSync(this.ledgerPath);
    this._initDb();

    this.listeners = new Set();
  }

  _initDb() {
    this.db.exec(`
      PRAGMA busy_timeout = 3000;
      PRAGMA journal_mode = WAL;

      CREATE TABLE IF NOT EXISTS diff_ledger (
        id TEXT PRIMARY KEY,
        file_path TEXT NOT NULL,
        file_key TEXT NOT NULL,
        file_kind TEXT NOT NULL,
        actor TEXT NOT NULL,
        summary TEXT NOT NULL,
        base_revision TEXT NOT NULL,
        result_revision TEXT NOT NULL,
        before_blob BLOB NOT NULL,
        after_blob BLOB NOT NULL,
        before_preview TEXT NOT NULL,
        after_preview TEXT NOT NULL,
        meta_json TEXT,
        created_at INTEGER NOT NULL,
        undone_at INTEGER
      );
      CREATE INDEX IF NOT EXISTS idx_diff_file_key ON diff_ledger(file_key, created_at DESC);
      CREATE INDEX IF NOT EXISTS idx_diff_created ON diff_ledger(created_at DESC);

      CREATE TABLE IF NOT EXISTS workspace_state (
        workspace_key TEXT PRIMARY KEY,
        workspace_path TEXT NOT NULL,
        state_json TEXT NOT NULL,
        updated_at INTEGER NOT NULL
      );

      CREATE TABLE IF NOT EXISTS recent_files (
        file_key TEXT PRIMARY KEY,
        file_path TEXT NOT NULL,
        file_kind TEXT NOT NULL,
        workspace_path TEXT,
        position_json TEXT,
        opened_at INTEGER NOT NULL
      );
      CREATE INDEX IF NOT EXISTS idx_recent_opened ON recent_files(opened_at DESC);
    `);
  }

  onBroadcast(fn) {
    this.listeners.add(fn);
    return () => this.listeners.delete(fn);
  }

  broadcast(event) {
    for (const fn of this.listeners) {
      try {
        fn(event);
      } catch {
        // ignore listener failure
      }
    }
  }

  recordRecentFile(filePath, workspacePath = '', position = null) {
    const canon = canonicalizePath(filePath);
    const key = fileKeyOf(canon);
    const kind = detectFileCategory(canon);
    const now = Date.now();
    const existing = this.db.prepare('SELECT position_json FROM recent_files WHERE file_key = ?').get(key);
    const posJson = position !== null
      ? JSON.stringify(position)
      : (existing?.position_json ?? null);
    this.db.prepare(`
      INSERT OR REPLACE INTO recent_files (file_key, file_path, file_kind, workspace_path, position_json, opened_at)
      VALUES (?, ?, ?, ?, ?, ?)
    `).run(key, canon, kind, workspacePath || '', posJson, now);
  }

  listRecentFiles(limit = 25) {
    const rows = this.db.prepare(`
      SELECT file_path AS filePath, file_kind AS fileKind, workspace_path AS workspacePath, position_json AS positionJson, opened_at AS openedAt
      FROM recent_files
      ORDER BY opened_at DESC
      LIMIT ?
    `).all(Math.max(1, Math.min(100, Number(limit) || 25)));
    return rows
      .filter((r) => fs.existsSync(r.filePath))
      .map((r) => ({
        filePath: r.filePath,
        fileName: path.basename(r.filePath),
        fileKind: r.fileKind,
        workspacePath: r.workspacePath,
        position: r.positionJson ? JSON.parse(r.positionJson) : null,
        openedAt: r.openedAt,
      }));
  }

  saveWorkspaceState(workspacePath, state) {
    const canon = canonicalizePath(workspacePath || process.cwd());
    const key = fileKeyOf(canon);
    this.db.prepare(`
      INSERT OR REPLACE INTO workspace_state (workspace_key, workspace_path, state_json, updated_at)
      VALUES (?, ?, ?, ?)
    `).run(key, canon, JSON.stringify(state || {}), Date.now());
  }

  loadWorkspaceState(workspacePath) {
    const canon = canonicalizePath(workspacePath || process.cwd());
    const key = fileKeyOf(canon);
    const row = this.db.prepare('SELECT state_json FROM workspace_state WHERE workspace_key = ?').get(key);
    if (!row?.state_json) return null;
    try {
      return JSON.parse(row.state_json);
    } catch {
      return null;
    }
  }

  recordDiff({
    filePath,
    fileKind,
    actor = 'ai',
    summary = 'Document updated',
    baseRevision,
    resultRevision,
    beforeBytes,
    afterBytes,
    beforePreview,
    afterPreview,
    meta = null,
  }) {
    const canon = canonicalizePath(filePath);
    const key = fileKeyOf(canon);
    const id = crypto.randomUUID();
    const beforeBuf = Buffer.isBuffer(beforeBytes) ? beforeBytes : Buffer.from(String(beforeBytes ?? ''), 'utf8');
    const afterBuf = Buffer.isBuffer(afterBytes) ? afterBytes : Buffer.from(String(afterBytes ?? ''), 'utf8');
    const bPrev = typeof beforePreview === 'string' ? beforePreview : beforeBuf.toString('utf8');
    const aPrev = typeof afterPreview === 'string' ? afterPreview : afterBuf.toString('utf8');
    const now = Date.now();

    this.db.prepare(`
      INSERT INTO diff_ledger (
        id, file_path, file_key, file_kind, actor, summary,
        base_revision, result_revision, before_blob, after_blob,
        before_preview, after_preview, meta_json, created_at, undone_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, NULL)
    `).run(
      id,
      canon,
      key,
      fileKind || detectFileCategory(canon),
      actor,
      summary,
      baseRevision || makeRevision('before', beforeBuf),
      resultRevision || makeRevision('after', afterBuf),
      beforeBuf,
      afterBuf,
      bPrev.slice(0, 512_000),
      aPrev.slice(0, 512_000),
      meta ? JSON.stringify(meta) : null,
      now
    );

    const entry = {
      id,
      filePath: canon,
      fileKind: fileKind || detectFileCategory(canon),
      actor,
      summary,
      baseRevision,
      resultRevision,
      createdAt: now,
      undoneAt: null,
    };
    this.broadcast({ type: 'diff-recorded', entry });
    return entry;
  }

  listDiffs(filePath = null, limit = 30) {
    const cap = Math.max(1, Math.min(100, Number(limit) || 30));
    const rows = filePath
      ? this.db.prepare(`
          SELECT id, file_path AS filePath, file_kind AS fileKind, actor, summary,
                 base_revision AS baseRevision, result_revision AS resultRevision,
                 meta_json AS metaJson, created_at AS createdAt, undone_at AS undoneAt
          FROM diff_ledger
          WHERE file_key = ?
          ORDER BY created_at DESC
          LIMIT ?
        `).all(fileKeyOf(filePath), cap)
      : this.db.prepare(`
          SELECT id, file_path AS filePath, file_kind AS fileKind, actor, summary,
                 base_revision AS baseRevision, result_revision AS resultRevision,
                 meta_json AS metaJson, created_at AS createdAt, undone_at AS undoneAt
          FROM diff_ledger
          ORDER BY created_at DESC
          LIMIT ?
        `).all(cap);

    return rows.map((r) => ({
      ...r,
      fileName: path.basename(r.filePath),
      meta: r.metaJson ? JSON.parse(r.metaJson) : null,
      metaJson: undefined,
    }));
  }

  getDiffDetail(diffId) {
    const row = this.db.prepare(`
      SELECT id, file_path AS filePath, file_kind AS fileKind, actor, summary,
             base_revision AS baseRevision, result_revision AS resultRevision,
             before_preview AS beforePreview, after_preview AS afterPreview,
             meta_json AS metaJson, created_at AS createdAt, undone_at AS undoneAt
      FROM diff_ledger
      WHERE id = ?
    `).get(String(diffId || ''));
    if (!row) return null;
    return {
      ...row,
      fileName: path.basename(row.filePath),
      meta: row.metaJson ? JSON.parse(row.metaJson) : null,
      metaJson: undefined,
    };
  }

  async rollbackDiff(diffId) {
    const row = this.db.prepare(`
      SELECT id, file_path, file_kind, summary, before_blob, after_blob, before_preview, undone_at
      FROM diff_ledger
      WHERE id = ?
    `).get(String(diffId || ''));
    if (!row) {
      throw new Error(`Diff record not found: ${diffId}`);
    }
    if (row.undone_at) {
      throw new Error(`Diff record ${diffId} was already rolled back.`);
    }

    const filePath = row.file_path;
    const beforeBuf = Buffer.from(row.before_blob);

    // If Markdown has an active MarkPilot live room with online editors, append into the room!
    if (row.file_kind === 'markdown') {
      const room = await this.liveDocs.readRoom(filePath);
      if (room && room.members > 0) {
        const targetText = normalizeLf(beforeBuf.toString('utf8'));
        const changes = [{ from: 0, to: room.text.length, insert: targetText }];
        const groupId = crypto.randomUUID();
        const appended = await this.liveDocs.append(filePath, {
          epoch: room.epoch,
          baseVersion: room.version,
          baseText: room.text,
          changes,
          actor: 'agent',
          groupId,
        });
        this.db.prepare('UPDATE diff_ledger SET undone_at = ? WHERE id = ?').run(Date.now(), row.id);
        const newRev = `rev1:live:${appended.epoch}:${appended.version}:${sha256Hex(targetText.replace(/^\uFEFF/, ''))}`;
        this.broadcast({
          type: 'live-refresh',
          filePath,
          epoch: appended.epoch,
          version: appended.version,
          revision: newRev,
          forceSave: true,
        });
        this.broadcast({
          type: 'file-updated',
          filePath,
          fileKind: row.file_kind,
          actor: 'rollback',
          revision: newRev,
          liveEpoch: appended.epoch,
          liveVersion: appended.version,
          diffId: row.id,
        });
        return { ok: true, filePath, revision: newRev, rolledBackId: row.id, mode: 'live-room' };
      }
      await this.liveDocs.external(filePath, async () => {
        await writeFileAtomic(filePath, beforeBuf);
        return { ok: true };
      });
      const now = Date.now();
      this.db.prepare('UPDATE diff_ledger SET undone_at = ? WHERE id = ?').run(now, row.id);
      const newRev = makeRevision('disk', beforeBuf);
      this.broadcast({
        type: 'file-updated',
        filePath,
        fileKind: row.file_kind,
        actor: 'rollback',
        revision: newRev,
        diffId: row.id,
      });
      return { ok: true, filePath, revision: newRev, rolledBackId: row.id, mode: 'disk-external' };
    }

    await writeFileAtomic(filePath, beforeBuf);
    const now = Date.now();
    this.db.prepare('UPDATE diff_ledger SET undone_at = ? WHERE id = ?').run(now, row.id);
    const newRev = makeRevision('disk', beforeBuf);
    this.broadcast({
      type: 'file-updated',
      filePath,
      fileKind: row.file_kind,
      actor: 'rollback',
      revision: newRev,
      diffId: row.id,
    });
    return { ok: true, filePath, revision: newRev, rolledBackId: row.id, mode: 'disk-atomic' };
  }

  /**
   * Authoritative Markdown read (checks MarkPilot LiveDocuments room first, then disk).
   */
  async readMarkdownState(filePath) {
    const canon = canonicalizePath(filePath);
    const room = await this.liveDocs.readRoom(canon);
    if (room && room.members > 0) {
      const text = room.text;
      const sha = sha256Hex(normalizeLf(text).replace(/^\uFEFF/, ''));
      return {
        filePath: canon,
        authority: 'live',
        epoch: room.epoch,
        version: room.version,
        savedVersion: room.savedVersion,
        dirty: room.version !== room.savedVersion,
        revision: `rev1:live:${room.epoch}:${room.version}:${sha}`,
        text,
        sha256: sha,
      };
    }
    const raw = await fsp.readFile(canon);
    const text = normalizeLf(this.textCodec.decodeDocument(raw, canon).text);
    const sha = sha256Hex(text.replace(/^\uFEFF/, ''));
    return {
      filePath: canon,
      authority: 'disk',
      epoch: null,
      version: null,
      savedVersion: null,
      dirty: false,
      revision: `rev1:disk:${raw.length}:${sha}`,
      text,
      rawBytes: raw,
      sha256: sha,
    };
  }

  /**
   * Authoritative Markdown AI edit:
   * - Validates optional baseRevision
   * - Computes minimal splice change [{ from, to, insert }]
   * - If a live room is active, appends directly into MarkPilot's LiveDocuments room AND saves cleanly if room was clean
   * - Otherwise writes atomically to disk
   * - Records full before/after entry in Studio Diff Ledger
   */
  async applyMarkdownEdit({ filePath, baseRevision, mutateText, summary = 'AI edited Markdown', actor = 'ai' }) {
    const canon = canonicalizePath(filePath);
    const state = await this.readMarkdownState(canon);

    if (baseRevision && baseRevision !== state.revision) {
      // Also allow matching by trailing sha256 so cross-authority disk<->live clean transitions never false-conflict
      const baseSha = String(baseRevision).split(':').pop();
      if (!baseSha || baseSha !== state.sha256) {
        const err = new Error(
          `Revision conflict on ${path.basename(canon)}: expected ${baseRevision}, current is ${state.revision}. Re-read before editing.`
        );
        err.code = 'STUDIO_STALE_REVISION';
        throw err;
      }
    }

    const beforeText = state.text;
    const nextRaw = await mutateText(beforeText);
    const afterText = normalizeLf(nextRaw);

    if (afterText === beforeText) {
      return {
        ok: true,
        unchanged: true,
        filePath: canon,
        revision: state.revision,
      };
    }

    const splice = computeMinimalSplice(beforeText, afterText);
    let resultRevision;

    if (state.authority === 'live' && state.epoch) {
      const groupId = crypto.randomUUID();
      const appended = await this.liveDocs.append(canon, {
        epoch: state.epoch,
        baseVersion: state.version,
        baseText: beforeText,
        changes: [splice],
        actor: 'agent',
        groupId,
        group: {
          groupId,
          kind: 'edit',
          baseRevision: state.revision,
          changes: [{ ...splice, removed: beforeText.slice(splice.from, splice.to) }],
        },
      });
      const afterSha = sha256Hex(afterText.replace(/^\uFEFF/, ''));
      resultRevision = `rev1:live:${appended.epoch}:${appended.version}:${afterSha}`;
      // Notify open MarkPilot iframes via WebSocket to call liveDocument.refresh() immediately!
      this.broadcast({
        type: 'live-refresh',
        filePath: canon,
        epoch: appended.epoch,
        version: appended.version,
        revision: resultRevision,
      });
    } else {
      const outBytes = Buffer.from(afterText, 'utf8');
      await this.liveDocs.external(canon, async () => {
        await writeFileAtomic(canon, outBytes);
        return { ok: true };
      });
      const afterSha = sha256Hex(afterText.replace(/^\uFEFF/, ''));
      resultRevision = `rev1:disk:${outBytes.length}:${afterSha}`;
    }

    const diffEntry = this.recordDiff({
      filePath: canon,
      fileKind: 'markdown',
      actor,
      summary,
      baseRevision: state.revision,
      resultRevision,
      beforeBytes: Buffer.from(beforeText, 'utf8'),
      afterBytes: Buffer.from(afterText, 'utf8'),
      beforePreview: beforeText,
      afterPreview: afterText,
    });

    this.broadcast({
      type: 'file-updated',
      filePath: canon,
      fileKind: 'markdown',
      actor,
      revision: resultRevision,
      diffId: diffEntry.id,
    });

    return {
      ok: true,
      filePath: canon,
      authority: state.authority,
      baseRevision: state.revision,
      revision: resultRevision,
      diffId: diffEntry.id,
      linesBefore: beforeText.split('\n').length,
      linesAfter: afterText.split('\n').length,
    };
  }

  close() {
    try {
      this.db?.close();
    } catch {
      // ignore
    }
  }
}

export function computeMinimalSplice(before, after) {
  let start = 0;
  const minLen = Math.min(before.length, after.length);
  while (start < minLen && before.charCodeAt(start) === after.charCodeAt(start)) {
    start++;
  }
  let endBefore = before.length;
  let endAfter = after.length;
  while (
    endBefore > start &&
    endAfter > start &&
    before.charCodeAt(endBefore - 1) === after.charCodeAt(endAfter - 1)
  ) {
    endBefore--;
    endAfter--;
  }
  return {
    from: start,
    to: endBefore,
    insert: after.slice(start, endAfter),
  };
}

export async function writeFileAtomic(targetPath, bytes) {
  const abs = path.resolve(targetPath);
  await fsp.mkdir(path.dirname(abs), { recursive: true });
  const tmp = `${abs}.studio-tmp-${process.pid}-${crypto.randomUUID().slice(0, 8)}`;
  try {
    const handle = await fsp.open(tmp, 'w', 0o666);
    try {
      await handle.writeFile(bytes);
      await handle.sync();
    } finally {
      await handle.close();
    }
    try {
      await fsp.rename(tmp, abs);
    } catch {
      await fsp.copyFile(tmp, abs);
      await fsp.unlink(tmp).catch(() => {});
    }
  } finally {
    await fsp.unlink(tmp).catch(() => {});
  }
}
