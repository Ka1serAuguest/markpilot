import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import crypto from 'node:crypto';
import { createRequire } from 'node:module';
import { DatabaseSync } from 'node:sqlite';
import { z } from 'zod';

const requireCjs = createRequire(import.meta.url);
const fileLocks = new Map();
const directoryLocks = new Set();
const MAX_DIFF_BYTES = 400 * 1024;
const DIFFS_PER_FILE = 60;

const annotationSchema = z.object({
  id: z.string().trim().min(1).optional(),
  filePath: z.string().min(1).refine((value) => value.trim() && !value.includes('\0')).optional(),
  fileKind: z.string().min(1).optional(),
  kind: z.string().min(1).optional(),
  anchor: z.record(z.unknown()).optional(),
  content: z.string().optional(),
  color: z.string().nullable().optional(),
  author: z.string().min(1).optional(),
  resolved: z.boolean().optional(),
});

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
  const tail = [];
  let parent = abs;
  for (;;) {
    try {
      return path.join(fs.realpathSync(parent), ...tail);
    } catch (error) {
      const next = path.dirname(parent);
      if (error.code !== 'ENOENT' || next === parent) return abs;
      tail.unshift(path.basename(parent));
      parent = next;
    }
  }
}

export function fileKeyOf(filePath) {
  return canonicalKey(canonicalizePath(filePath));
}

function canonicalKey(filePath) {
  return process.platform === 'win32' ? filePath.toLowerCase() : filePath;
}

export function isPathWithin(root, filePath) {
  const relative = path.relative(root, filePath);
  return !path.isAbsolute(relative) && relative !== '..' && !relative.startsWith(`..${path.sep}`);
}

async function lockPaths(filePaths, fn, subtree = false) {
  const keys = [...new Set(filePaths.map(fileKeyOf))];
  const blockers = new Set(keys.map((key) => fileLocks.get(key)));
  for (const lock of directoryLocks) {
    if (lock.keys.some((dir) => keys.some((key) => isPathWithin(dir, key)))) blockers.add(lock.done);
  }
  if (subtree) {
    for (const [key, done] of fileLocks) {
      if (keys.some((dir) => isPathWithin(dir, key))) blockers.add(done);
    }
  }

  // Reserve every key before waiting so two moves cannot deadlock on opposite paths.
  let release;
  const done = new Promise((resolve) => { release = resolve; });
  const lock = { keys, done };
  for (const key of keys) fileLocks.set(key, done);
  if (subtree) directoryLocks.add(lock);
  try {
    await Promise.all(blockers);
    return await fn();
  } finally {
    for (const key of keys) {
      if (fileLocks.get(key) === done) fileLocks.delete(key);
    }
    directoryLocks.delete(lock);
    release();
  }
}

export function withPathLock(filePath, fn) {
  return lockPaths([filePath], fn);
}

export function studioError(code, message, details = {}) {
  return Object.assign(new Error(message), { code, ...details });
}

function textSha(text) {
  return sha256Hex(normalizeLf(text).replace(/^\uFEFF/, ''));
}

function revisionSha(revision) {
  return /:([a-f\d]{64})$/i.exec(String(revision))?.[1];
}

function liveRevision(room) {
  return `rev1:live:${room.epoch}:${room.version}:${textSha(room.text)}`;
}

export function assertBaseRevision(filePath, expectedRevision, currentRevision, allowSameText = false) {
  if (!expectedRevision || expectedRevision === currentRevision) return;
  const expectedSha = revisionSha(expectedRevision);
  if (allowSameText && expectedSha && expectedSha === revisionSha(currentRevision)) return;
  throw studioError('STUDIO_STALE_REVISION',
    `Revision conflict on ${path.basename(filePath)}: expected ${expectedRevision}, current is ${currentRevision}. Re-read before editing.`,
    { currentRevision, expectedRevision });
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

function annotationFromRow(row) {
  return {
    id: row.id,
    filePath: row.file_path,
    fileKind: row.file_kind,
    kind: row.kind,
    anchor: JSON.parse(row.anchor_json),
    content: row.content,
    color: row.color,
    author: row.author,
    resolved: Boolean(row.resolved),
    createdAt: row.created_at,
    updatedAt: row.updated_at,
  };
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

      CREATE TABLE IF NOT EXISTS file_annotations (
        id TEXT PRIMARY KEY,
        file_path TEXT NOT NULL,
        file_key TEXT NOT NULL,
        file_kind TEXT NOT NULL,
        kind TEXT NOT NULL DEFAULT 'bookmark',
        anchor_json TEXT NOT NULL,
        content TEXT NOT NULL DEFAULT '',
        color TEXT,
        author TEXT NOT NULL DEFAULT 'user',
        resolved INTEGER NOT NULL DEFAULT 0,
        created_at INTEGER NOT NULL,
        updated_at INTEGER NOT NULL
      );
      CREATE INDEX IF NOT EXISTS idx_annotations_file_key ON file_annotations(file_key, created_at ASC);
    `);
  }

  withFileLock(filePath, fn) {
    return withPathLock(filePath, fn);
  }

  withFileLocks(filePaths, fn, { subtree = false } = {}) {
    return lockPaths(filePaths, fn, subtree);
  }

  _transaction(fn) {
    this.db.exec('BEGIN IMMEDIATE');
    try {
      const result = fn();
      this.db.exec('COMMIT');
      return result;
    } catch (error) {
      try { this.db.exec('ROLLBACK'); } catch { /* SQLite may already have rolled back. */ }
      throw error;
    }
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

  renamePath(fromPath, toPath) {
    const movedPath = (value) => value && isPathWithin(fromPath, path.resolve(value))
      ? path.join(toPath, path.relative(fromPath, path.resolve(value)))
      : value;

    this._transaction(() => {
      const recent = this.db.prepare('SELECT * FROM recent_files').all();
      const annotations = this.db.prepare('SELECT id, file_path FROM file_annotations').all();
      const deleteRecent = this.db.prepare('DELETE FROM recent_files WHERE file_key = ?');
      const updateRecent = this.db.prepare(`
        INSERT OR REPLACE INTO recent_files (file_key, file_path, file_kind, workspace_path, position_json, opened_at)
        VALUES (?, ?, ?, ?, ?, ?)
      `);
      for (const row of recent) {
        const nextPath = movedPath(row.file_path);
        const workspace = movedPath(row.workspace_path);
        if (nextPath === row.file_path && workspace === row.workspace_path) continue;
        deleteRecent.run(row.file_key);
        updateRecent.run(canonicalKey(nextPath), nextPath, detectFileCategory(nextPath), workspace, row.position_json, row.opened_at);
      }
      const updateAnnotation = this.db.prepare(`
        UPDATE file_annotations SET file_path = ?, file_key = ?, file_kind = ?, updated_at = ? WHERE id = ?
      `);
      for (const row of annotations) {
        const nextPath = movedPath(row.file_path);
        if (nextPath !== row.file_path) {
          updateAnnotation.run(nextPath, canonicalKey(nextPath), detectFileCategory(nextPath), Date.now(), row.id);
        }
      }
      // A failed rename rolls back the staged path changes, including on overwrite.
      fs.renameSync(fromPath, toPath);
    });
  }

  listAnnotations(filePath = null, workspacePath = null) {
    const rows = filePath
      ? this.db.prepare('SELECT * FROM file_annotations WHERE file_key = ? ORDER BY created_at, rowid').all(fileKeyOf(filePath))
      : this.db.prepare('SELECT * FROM file_annotations ORDER BY created_at, rowid').all();
    const root = workspacePath ? fileKeyOf(workspacePath) : null;
    return rows.filter((row) => !root || isPathWithin(root, row.file_key)).map(annotationFromRow);
  }

  upsertAnnotation(payload) {
    const parsed = annotationSchema.safeParse(payload);
    if (!parsed.success) {
      const issue = parsed.error.issues[0];
      throw studioError('STUDIO_BAD_REQUEST', `${issue.path.join('.') || 'annotation'}: ${issue.message}`);
    }
    const input = parsed.data;
    const id = input.id ?? crypto.randomUUID();
    const existing = this.db.prepare('SELECT * FROM file_annotations WHERE id = ?').get(id);
    const target = input.filePath ?? existing?.file_path;
    if (!target) throw studioError('STUDIO_BAD_REQUEST', 'An annotation requires filePath.');
    const filePath = canonicalizePath(target);
    const fileKind = input.fileKind ?? (existing?.file_path === filePath ? existing.file_kind : detectFileCategory(filePath));
    const now = Date.now();
    const row = this.db.prepare(`
      INSERT INTO file_annotations (
        id, file_path, file_key, file_kind, kind, anchor_json, content, color, author, resolved, created_at, updated_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      ON CONFLICT(id) DO UPDATE SET
        file_path = excluded.file_path, file_key = excluded.file_key, file_kind = excluded.file_kind,
        kind = excluded.kind, anchor_json = excluded.anchor_json, content = excluded.content,
        color = excluded.color, author = excluded.author, resolved = excluded.resolved, updated_at = excluded.updated_at
      RETURNING *
    `).get(
      id, filePath, fileKeyOf(filePath), fileKind, input.kind ?? existing?.kind ?? 'bookmark',
      input.anchor === undefined ? existing?.anchor_json ?? '{}' : JSON.stringify(input.anchor),
      input.content ?? existing?.content ?? '', input.color === undefined ? existing?.color ?? null : input.color,
      input.author ?? existing?.author ?? 'user', Number(input.resolved ?? existing?.resolved ?? false),
      existing?.created_at ?? now, now,
    );
    const annotation = annotationFromRow(row);
    this.broadcast({ type: 'annotation-updated', action: 'upsert', annotation });
    return annotation;
  }

  deleteAnnotation(id) {
    if (typeof id !== 'string' || !id.trim()) throw studioError('STUDIO_BAD_REQUEST', 'An annotation id is required.');
    const row = this.db.prepare('DELETE FROM file_annotations WHERE id = ? RETURNING *').get(id.trim());
    if (!row) return null;
    const annotation = annotationFromRow(row);
    this.broadcast({ type: 'annotation-updated', action: 'delete', annotation });
    return annotation;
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
    const kind = fileKind || detectFileCategory(canon);
    const storedBase = baseRevision || makeRevision('before', beforeBuf);
    const storedResult = resultRevision || makeRevision('after', afterBuf);

    this._transaction(() => {
      this.db.prepare(`
        INSERT INTO diff_ledger (
          id, file_path, file_key, file_kind, actor, summary,
          base_revision, result_revision, before_blob, after_blob,
          before_preview, after_preview, meta_json, created_at, undone_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, NULL)
      `).run(
        id, canon, key, kind, actor, summary, storedBase, storedResult, beforeBuf, afterBuf,
        bPrev.slice(0, 512_000), aPrev.slice(0, 512_000), meta ? JSON.stringify(meta) : null, now,
      );
      this._pruneDiffLedger(key);
    });

    const entry = {
      id,
      filePath: canon,
      fileKind: kind,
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

  _pruneDiffLedger(fileKey) {
    this.db.prepare(`
      DELETE FROM diff_ledger WHERE rowid IN (
        SELECT rowid FROM diff_ledger WHERE file_key = ? ORDER BY created_at DESC, rowid DESC LIMIT -1 OFFSET ?
      )
    `).run(fileKey, DIFFS_PER_FILE);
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
          ORDER BY created_at DESC, rowid DESC
          LIMIT ?
        `).all(fileKeyOf(filePath), cap)
      : this.db.prepare(`
          SELECT id, file_path AS filePath, file_kind AS fileKind, actor, summary,
                 base_revision AS baseRevision, result_revision AS resultRevision,
                 meta_json AS metaJson, created_at AS createdAt, undone_at AS undoneAt
          FROM diff_ledger
          ORDER BY created_at DESC, rowid DESC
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
    const { hunks, ...stats } = computeUnifiedDiff(row.beforePreview, row.afterPreview);
    return {
      ...row,
      fileName: path.basename(row.filePath),
      meta: row.metaJson ? JSON.parse(row.metaJson) : null,
      metaJson: undefined,
      stats,
      hunks,
    };
  }

  rollbackDiff(diffId, { force = false } = {}) {
    return this._restoreDiff(diffId, 'rollback', force);
  }

  redoDiff(diffId, { force = false } = {}) {
    return this._restoreDiff(diffId, 'redo', force);
  }

  async _restoreDiff(diffId, actor, force) {
    const id = String(diffId || '');
    const target = this.db.prepare('SELECT file_path FROM diff_ledger WHERE id = ?').get(id);
    const missing = () => studioError('STUDIO_FILE_NOT_FOUND', `Diff record not found: ${id}`);
    if (!target) throw missing();

    return this.withFileLock(target.file_path, async () => {
      const row = this.db.prepare('SELECT * FROM diff_ledger WHERE id = ?').get(id);
      if (!row) throw missing();
      const redo = actor === 'redo';
      if ((row.undone_at !== null) !== redo) {
        throw studioError('STUDIO_ROLLBACK_CONFLICT', redo
          ? `Diff record ${id} must be rolled back before redo.`
          : `Diff record ${id} was already rolled back.`);
      }

      const filePath = row.file_path;
      const fileKind = row.file_kind;
      const expectedBytes = Buffer.from(redo ? row.before_blob : row.after_blob);
      const restoredBytes = Buffer.from(redo ? row.after_blob : row.before_blob);
      const expectedRevision = redo ? row.base_revision : row.result_revision;
      const match = (currentRevision, matches) => {
        if (!force && !matches) {
          throw studioError('STUDIO_ROLLBACK_CONFLICT',
            `Cannot ${actor} ${path.basename(filePath)}: expected ${expectedRevision}, current is ${currentRevision ?? 'missing'}.`,
            { currentRevision, expectedRevision });
        }
      };

      const room = fileKind === 'markdown' ? await this.liveDocs.readRoom(filePath) : null;
      let appended = null;
      let mode;
      let revision;
      if (room?.members > 0) {
        if (!force) {
          const expectedText = this.textCodec.decodeDocument(expectedBytes, filePath).text;
          match(liveRevision(room), room.text === expectedText ||
            (!redo && textSha(room.text) === revisionSha(expectedRevision)));
        }
        const text = this.textCodec.decodeDocument(restoredBytes, filePath).text;
        try {
          appended = await this.liveDocs.append(filePath, {
            epoch: room.epoch,
            baseVersion: room.version,
            baseText: room.text,
            changes: [{ from: 0, to: room.text.length, insert: text }],
            actor: 'agent',
            groupId: crypto.randomUUID(),
          });
        } catch (error) {
          if (error.code !== 'MP_LIVE_STALE') throw error;
          const current = await this.liveDocs.readRoom(filePath);
          throw studioError('STUDIO_ROLLBACK_CONFLICT', error.message, {
            currentRevision: current ? liveRevision(current) : null,
            expectedRevision,
          });
        }
        revision = liveRevision(appended);
        mode = 'live-room';
      } else {
        const write = async () => {
          if (!force) {
            const current = await this._readDiffTarget(filePath, fileKind);
            const sameBytes = current?.rawBytes.equals(expectedBytes);
            const sameRevision = !redo && current && (
              current.sha256 === revisionSha(expectedRevision) ||
              revisionSha(current.revision) === revisionSha(expectedRevision)
            );
            match(current?.revision ?? null, sameBytes || sameRevision);
          }
          await writeFileAtomic(filePath, restoredBytes);
          return { ok: true };
        };
        if (fileKind === 'markdown') {
          await this.liveDocs.external(filePath, write);
          mode = 'disk-external';
        } else {
          await write();
          mode = 'disk-atomic';
        }
        revision = makeRevision('disk', restoredBytes);
      }

      this.db.prepare('UPDATE diff_ledger SET undone_at = ? WHERE id = ?').run(redo ? null : Date.now(), id);
      if (appended) {
        this.broadcast({
          type: 'live-refresh',
          filePath,
          epoch: appended.epoch,
          version: appended.version,
          revision,
          forceSave: true,
        });
      }
      this.broadcast({
        type: 'file-updated',
        filePath,
        fileKind,
        actor,
        revision,
        ...(appended && { liveEpoch: appended.epoch, liveVersion: appended.version }),
        diffId: id,
      });
      return { ok: true, filePath, revision, [redo ? 'redoneId' : 'rolledBackId']: id, mode };
    });
  }

  async _readDiffTarget(filePath, kind) {
    let rawBytes;
    try {
      rawBytes = await fsp.readFile(filePath);
    } catch (error) {
      if (error.code === 'ENOENT') return null;
      throw error;
    }
    const revision = makeRevision(kind === 'markdown' ? 'disk' : kind, rawBytes);
    const sha256 = revisionSha(revision);
    if (kind === 'markdown' || kind === 'code') {
      try {
        const document = this._describeText(filePath, rawBytes, this.textCodec.decodeDocument(rawBytes, filePath), kind);
        return { rawBytes, revision: document.revision, sha256 };
      } catch (error) {
        if (error.code !== 'MP_BINARY' && error.code !== 'MP_ENCODING') throw error;
      }
    }
    return { rawBytes, revision, sha256 };
  }

  _describeText(filePath, rawBytes, decoded, kind) {
    const sha256 = textSha(decoded.text);
    const disk = kind === 'disk' || kind === 'markdown';
    const size = disk ? rawBytes.length : Buffer.byteLength(decoded.text.replace(/^\uFEFF/, ''), 'utf8');
    const revision = `rev1:${disk ? 'disk' : kind}:${size}:${sha256}`;
    return { filePath, rawBytes, ...decoded, sha256, revision };
  }

  async readTextDocument(filePath, kind = 'code') {
    const canon = canonicalizePath(filePath);
    const rawBytes = await fsp.readFile(canon);
    return this._describeText(canon, rawBytes, this.textCodec.decodeDocument(rawBytes, canon), kind);
  }

  async writeTextDocument(filePath, nextLfText, formatMeta = {}) {
    const canon = canonicalizePath(filePath);
    const kind = formatMeta.kind ?? 'code';
    let existing;
    try {
      existing = await this.readTextDocument(canon, kind);
    } catch (error) {
      if (error.code !== 'ENOENT') throw error;
    }
    const expected = formatMeta.expectedBytes;
    if (expected !== undefined && (expected === null ? existing : !existing?.rawBytes.equals(expected))) {
      throw studioError('STUDIO_STALE_REVISION', `File changed while editing: ${canon}`, {
        currentRevision: existing?.revision ?? null,
        expectedRevision: formatMeta.expectedRevision,
      });
    }
    const text = normalizeLf(nextLfText);
    if (existing?.text === text) return existing;
    const { encoding = 'utf8', bom = encoding !== 'utf8', eol = '\n' } = existing ?? formatMeta;
    const rawBytes = this.textCodec.encodeDocument(text, { bom, eol, encoding });
    await writeFileAtomic(canon, rawBytes);
    return this._describeText(canon, rawBytes, { text, bom, eol, encoding }, kind);
  }

  /** Read the active Markdown room, falling back to the decoded disk document. */
  async readMarkdownState(filePath) {
    const canon = canonicalizePath(filePath);
    const room = await this.liveDocs.readRoom(canon);
    if (room?.members > 0) {
      return {
        filePath: canon,
        authority: 'live',
        epoch: room.epoch,
        version: room.version,
        savedVersion: room.savedVersion,
        dirty: room.version !== room.savedVersion,
        revision: liveRevision(room),
        text: room.text,
        sha256: textSha(room.text),
      };
    }
    return {
      ...(await this.readTextDocument(canon, 'disk')),
      authority: 'disk',
      epoch: null,
      version: null,
      savedVersion: null,
      dirty: false,
    };
  }

  async applyMarkdownEdit({ filePath, baseRevision, mutateText, summary = 'AI edited Markdown', actor = 'ai' }) {
    return this.withFileLock(filePath, async () => {
      const state = await this.readMarkdownState(filePath);
      const canon = state.filePath;
      const matchesBytes = baseRevision && state.rawBytes && revisionSha(baseRevision) === sha256Hex(state.rawBytes);
      if (!matchesBytes) assertBaseRevision(canon, baseRevision, state.revision, true);

      const beforeText = state.text;
      const afterText = normalizeLf(await mutateText(beforeText));
      if (afterText === beforeText) {
        return { ok: true, unchanged: true, filePath: canon, revision: state.revision };
      }

      let beforeBytes = state.rawBytes;
      let afterBytes;
      let resultRevision;
      if (state.authority === 'live' && state.epoch) {
        // Encode live snapshots in the disk format so they also work after the room closes.
        let format;
        try {
          format = await this.readTextDocument(canon, 'disk');
        } catch (error) {
          if (!['ENOENT', 'MP_BINARY', 'MP_ENCODING'].includes(error.code)) throw error;
        }
        beforeBytes = format?.text === beforeText
          ? format.rawBytes
          : this.textCodec.encodeDocument(beforeText, format);
        afterBytes = this.textCodec.encodeDocument(afterText, format);
        const splice = computeMinimalSplice(beforeText, afterText);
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
        resultRevision = liveRevision(appended);
        this.broadcast({
          type: 'live-refresh',
          filePath: canon,
          epoch: appended.epoch,
          version: appended.version,
          revision: resultRevision,
        });
      } else {
        const document = await this.liveDocs.external(canon, async () => {
          const written = await this.writeTextDocument(canon, afterText, {
            kind: 'disk',
            expectedBytes: state.rawBytes,
            expectedRevision: state.revision,
          });
          return { ok: true, ...written };
        });
        afterBytes = document.rawBytes;
        resultRevision = document.revision;
      }

      const entry = this.recordDiff({
        filePath: canon,
        fileKind: 'markdown',
        actor,
        summary,
        baseRevision: state.revision,
        resultRevision,
        beforeBytes,
        afterBytes,
        beforePreview: beforeText,
        afterPreview: afterText,
      });
      this.broadcast({
        type: 'file-updated',
        filePath: canon,
        fileKind: 'markdown',
        actor,
        revision: resultRevision,
        diffId: entry.id,
      });
      return {
        ok: true,
        filePath: canon,
        authority: state.authority,
        baseRevision: state.revision,
        revision: resultRevision,
        diffId: entry.id,
        linesBefore: beforeText.split('\n').length,
        linesAfter: afterText.split('\n').length,
      };
    });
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
    await fsp.rename(tmp, abs);
  } finally {
    await fsp.unlink(tmp).catch(() => {});
  }
}

function parseAtxHeading(line) {
  const match = /^ {0,3}(#{1,6})(?:[ \t]+(.*)|$)/.exec(line);
  if (!match) return null;
  const title = (match[2] ?? '').replace(/(?:^|[ \t]+)#+[ \t]*$/, '').trim();
  return { level: match[1].length, title };
}

export function extractMarkdownStructure(text) {
  const lines = normalizeLf(text).split('\n');
  if (lines.at(-1) === '') lines.pop();
  const headings = [];
  const mathBlocks = [];
  const mermaidBlocks = [];
  const sections = [];
  const slugs = new Set();
  const slugSuffixes = new Map();
  const mathClose = /(?<!\\)\$\$[ \t]*$/;
  const lastMathEnd = lines.findLastIndex((line) => mathClose.test(line));
  let frontmatter = null;
  let start = 0;
  if (/^\uFEFF?---[ \t]*$/.test(lines[0] ?? '')) {
    const end = lines.findIndex((line, index) => index > 0 && /^(?:---|\.\.\.)[ \t]*$/.test(line));
    if (end !== -1) {
      frontmatter = { raw: lines.slice(1, end).join('\n'), startLine: 1, endLine: end + 1 };
      start = end + 1;
    }
  }

  let fence = null;
  let math = null;
  for (let i = start; i < lines.length; i++) {
    const line = lines[i];
    const lineNumber = i + 1;
    if (fence) {
      const close = /^ {0,3}(`{3,}|~{3,})[ \t]*$/.exec(line);
      if (close && close[1][0] === fence.marker[0] && close[1].length >= fence.marker.length) {
        if (fence.mermaid) {
          mermaidBlocks.push({ startLine: fence.startLine, endLine: lineNumber, code: lines.slice(fence.startLine, i).join('\n') });
        }
        fence = null;
      }
      continue;
    }

    const mathOpen = !math && /^ {0,3}\$\$(.*)$/.exec(line);
    if (math || (mathOpen && (i < lastMathEnd || mathClose.test(mathOpen[1])))) {
      const content = mathOpen ? mathOpen[1] : line;
      math ||= { startLine: lineNumber, lines: [] };
      const close = mathClose.exec(content);
      if (close) {
        math.lines.push(content.slice(0, close.index));
        mathBlocks.push({ startLine: math.startLine, endLine: lineNumber, latex: math.lines.join('\n').trim() });
        math = null;
      } else {
        math.lines.push(content);
      }
      continue;
    }

    const opening = /^ {0,3}(`{3,}|~{3,})(.*)$/.exec(line);
    if (opening && (opening[1][0] === '~' || !opening[2].includes('`'))) {
      fence = { marker: opening[1], startLine: lineNumber, mermaid: /^mermaid(?:\s|$)/i.test(opening[2].trim()) };
      continue;
    }

    const heading = parseAtxHeading(line);
    if (!heading) continue;
    while (sections.length && sections.at(-1).level >= heading.level) {
      sections.pop().endLine = i;
    }
    const base = heading.title.toLowerCase()
      .replace(/\[([^\]]+)\]\([^)]+\)/g, '$1')
      .replace(/[^\p{L}\p{M}\p{N}_\s-]/gu, '').trim().replace(/\s+/g, '-');
    let slug = base;
    let suffix = slugSuffixes.get(base) ?? 1;
    while (slugs.has(slug)) slug = `${base}-${suffix++}`;
    slugSuffixes.set(base, suffix);
    slugs.add(slug);
    const section = { ...heading, slug, line: lineNumber, endLine: lines.length };
    sections.push(section);
    headings.push(section);
  }

  if (fence?.mermaid) {
    mermaidBlocks.push({
      startLine: fence.startLine,
      endLine: lines.length,
      code: lines.slice(fence.startLine).join('\n'),
    });
  }
  return { frontmatter, headings, mathBlocks, mermaidBlocks };
}

export function applyMarkdownMutation(beforeText, spec) {
  const source = normalizeLf(beforeText);
  const badEdit = (message) => studioError('STUDIO_BAD_REQUEST', message);
  const object = (edit) => edit && typeof edit === 'object' && !Array.isArray(edit);
  if (!object(spec)) throw badEdit('A Markdown edit is required.');
  if (spec.edits !== undefined && !Array.isArray(spec.edits)) throw badEdit('edits must be an array.');

  let lines;
  let offsets;
  let structure;
  const loadLines = () => {
    if (lines) return;
    lines = source.split('\n');
    let start = 0;
    offsets = lines.map((line) => {
      const offset = start;
      start += line.length + 1;
      return offset;
    });
  };
  const atLine = (line) => offsets[line - 1] ?? source.length;
  const withLineBreaks = (from, to, insert) => {
    if (!insert) return { from, to, insert };
    const prefix = from && source[from - 1] !== '\n' ? '\n' : '';
    const suffix = (to < source.length || source.endsWith('\n')) && !insert.endsWith('\n') ? '\n' : '';
    return { from, to, insert: prefix + insert + suffix };
  };

  const patches = [];
  for (const edit of spec.edits ?? [spec]) {
    if (!object(edit) || (edit !== spec && edit.edits !== undefined)) throw badEdit('Expected an individual Markdown edit.');
    const replacement = normalizeLf(edit.newString);
    if (typeof edit.appendString === 'string') {
      const sep = source && !source.endsWith('\n') ? '\n' : '';
      patches.push({ from: source.length, to: source.length, insert: sep + normalizeLf(edit.appendString) });
      continue;
    }

    if (typeof edit.oldString === 'string' && edit.oldString.length) {
      const needle = normalizeLf(edit.oldString);
      let from = source.indexOf(needle);
      if (from === -1) throw badEdit('oldString was not found in the document. Re-read the file to get exact text.');
      do {
        const to = from + needle.length;
        patches.push({ from, to, insert: replacement });
        if (edit.replaceAll !== true) break;
        from = source.indexOf(needle, to);
      } while (from !== -1);
      continue;
    }

    if (edit.heading !== undefined) {
      if (typeof edit.heading !== 'string' || !edit.heading.trim()) throw badEdit('heading must be a non-empty string.');
      if (edit.headingLevel != null && (!Number.isInteger(edit.headingLevel) || edit.headingLevel < 1 || edit.headingLevel > 6)) {
        throw badEdit('headingLevel must be an integer from 1 to 6.');
      }
      loadLines();
      structure ??= extractMarkdownStructure(source);
      const target = edit.heading.trim();
      const atx = parseAtxHeading(target);
      const level = edit.headingLevel ?? atx?.level;
      const candidates = structure.headings.filter((heading) => level == null || heading.level === level);
      const title = (atx?.title ?? target).toLowerCase();
      const heading = candidates.find((item) => lines[item.line - 1].trim() === target) ??
        candidates.find((item) => item.title.toLowerCase() === title || item.slug === target.toLowerCase());
      if (!heading) throw badEdit(`Markdown heading not found: ${target}`);

      const start = atLine(heading.line);
      const bodyStart = atLine(heading.line + 1);
      const end = atLine(heading.endLine + 1);
      switch (edit.sectionMode ?? 'replace') {
        case 'replace':
          patches.push(withLineBreaks(replacement.startsWith('#') ? start : bodyStart, end, replacement));
          break;
        case 'append': {
          let lastLine = heading.endLine;
          while (lastLine > heading.line && !lines[lastLine - 1].trim()) lastLine--;
          const afterBody = atLine(lastLine + 1);
          patches.push(withLineBreaks(afterBody, afterBody, replacement));
          break;
        }
        case 'prepend':
          patches.push(withLineBreaks(bodyStart, bodyStart, replacement));
          break;
        case 'insertAfter':
          patches.push(withLineBreaks(end, end, replacement));
          break;
        default:
          throw badEdit('sectionMode must be replace, append, prepend, or insertAfter.');
      }
      continue;
    }

    if (edit.fromLine !== undefined) {
      if (!Number.isSafeInteger(edit.fromLine) || edit.fromLine < 1) throw badEdit('fromLine must be a positive integer.');
      loadLines();
      const first = edit.fromLine;
      if (first > lines.length + 1) throw badEdit(`fromLine ${first} exceeds document length (${lines.length} lines).`);
      const last = Number.isSafeInteger(edit.toLine) && edit.toLine >= first ? Math.min(edit.toLine, lines.length) : first;
      if (first > lines.length) {
        patches.push({ from: source.length, to: source.length, insert: '\n' + replacement });
      } else {
        const end = Math.min(last, lines.length);
        patches.push({ from: atLine(first), to: atLine(end) + lines[end - 1].length, insert: replacement });
      }
      continue;
    }

    if (typeof edit.newString === 'string') {
      patches.push({ from: 0, to: source.length, insert: replacement });
      continue;
    }
    throw badEdit('Provide appendString, oldString, fromLine, or a heading to edit.');
  }

  patches.sort((a, b) => a.from - b.from || a.to - b.to);
  const parts = [];
  let end = 0;
  let previousStart = -1;
  for (const patch of patches) {
    if (patch.from < end || patch.from === previousStart) {
      throw badEdit('Markdown edits overlap. All batch positions refer to the original document.');
    }
    parts.push(source.slice(end, patch.from), patch.insert);
    previousStart = patch.from;
    end = patch.to;
  }
  parts.push(source.slice(end));
  return parts.join('');
}

// Myers line diff. Each frontier stores the furthest old line reached on
// each diagonal. Bound both trace memory and comparisons on high-churn files.
function shortestLineEdits(before, after) {
  const oldLength = before.length;
  const newLength = after.length;
  const maxDistance = Math.min(oldLength + newLength, 1024);
  const trace = [];
  let remaining = 2_000_000;
  const inserts = (previous, distance, diagonal) => diagonal === -distance ||
    (diagonal !== distance && previous[distance + diagonal - 2] < previous[distance + diagonal]);

  for (let distance = 0; distance <= maxDistance; distance++) {
    const previous = trace.at(-1);
    const frontier = new Int32Array(distance * 2 + 1);
    for (let diagonal = -distance; diagonal <= distance; diagonal += 2) {
      let old = 0;
      if (distance) {
        old = inserts(previous, distance, diagonal)
          ? previous[distance + diagonal]
          : previous[distance + diagonal - 2] + 1;
      }
      let next = old - diagonal;
      while (old < oldLength && next < newLength && before[old] === after[next]) {
        if (--remaining === 0) return null;
        old++;
        next++;
      }
      frontier[distance + diagonal] = old;
      if (old !== oldLength || next !== newLength) continue;

      const reversed = [];
      for (let step = distance; step > 0; step--) {
        const k = old - next;
        const layer = trace[step - 1];
        const add = inserts(layer, step, k);
        const priorDiagonal = k + (add ? 1 : -1);
        const priorOld = layer[step - 1 + priorDiagonal];
        const priorNext = priorOld - priorDiagonal;
        while (old > priorOld && next > priorNext) {
          reversed.push('context');
          old--;
          next--;
        }
        reversed.push(add ? 'add' : 'del');
        old = priorOld;
        next = priorNext;
      }
      while (old-- > 0) reversed.push('context');
      return reversed.reverse();
    }
    trace.push(frontier);
  }
  return null;
}

export function computeUnifiedDiff(beforeText, afterText, contextLines = 3) {
  const before = String(beforeText ?? '');
  const after = String(afterText ?? '');
  const empty = { additions: 0, deletions: 0, hunks: [] };
  if (before === after) return empty;
  if (Buffer.byteLength(before) > MAX_DIFF_BYTES || Buffer.byteLength(after) > MAX_DIFF_BYTES) {
    return { ...empty, truncated: true };
  }

  // Keep the terminators in the comparison so an EOF newline change is visible.
  const oldText = normalizeLf(before).match(/[^\n]*\n|[^\n]+$/g) ?? [];
  const newText = normalizeLf(after).match(/[^\n]*\n|[^\n]+$/g) ?? [];
  const shortest = Math.min(oldText.length, newText.length);
  let prefix = 0;
  let suffix = 0;
  while (prefix < shortest && oldText[prefix] === newText[prefix]) prefix++;
  while (suffix < shortest - prefix && oldText[oldText.length - 1 - suffix] === newText[newText.length - 1 - suffix]) suffix++;
  const oldMiddle = oldText.slice(prefix, oldText.length - suffix);
  const newMiddle = newText.slice(prefix, newText.length - suffix);
  const middle = (oldMiddle.length && newMiddle.length ? shortestLineEdits(oldMiddle, newMiddle) : null) ??
    Array(oldMiddle.length).fill('del').concat(Array(newMiddle.length).fill('add'));
  const edits = Array(prefix).fill('context').concat(middle, Array(suffix).fill('context'));

  const context = Number.isSafeInteger(contextLines) ? Math.max(0, contextLines) : 3;
  const ranges = [];
  let additions = 0;
  let deletions = 0;
  edits.forEach((type, index) => {
    if (type === 'context') return;
    if (type === 'add') additions++;
    else deletions++;
    const start = Math.max(0, index - context);
    const end = Math.min(edits.length, index + context + 1);
    const previous = ranges.at(-1);
    if (previous && previous.end >= start) previous.end = end;
    else ranges.push({ start, end });
  });

  let old = 0;
  let next = 0;
  let offset = 0;
  const rangeLabel = (start, length) => length === 1 ? String(start) : `${start},${length}`;
  const hunks = ranges.map(({ start, end }) => {
    // Only unchanged lines can occur between hunks.
    old += start - offset;
    next += start - offset;
    const oldBefore = old;
    const newBefore = next;
    const lines = [];
    for (let index = start; index < end; index++) {
      const type = edits[index];
      const text = type === 'add' ? newText[next] : oldText[old];
      lines.push({
        type,
        text: text.endsWith('\n') ? text.slice(0, -1) : text,
        oldLine: type === 'add' ? null : ++old,
        newLine: type === 'del' ? null : ++next,
      });
    }
    offset = end;
    const oldLines = old - oldBefore;
    const newLines = next - newBefore;
    const oldStart = oldBefore + Number(oldLines > 0);
    const newStart = newBefore + Number(newLines > 0);
    const header = `@@ -${rangeLabel(oldStart, oldLines)} +${rangeLabel(newStart, newLines)} @@`;
    return { oldStart, oldLines, newStart, newLines, header, lines };
  });

  return { additions, deletions, hunks };
}
