import fsp from 'node:fs/promises';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';
import { canonicalizePath, detectFileCategory, normalizeLf, resolveMarkpilotRoot, studioError } from './live-hub.mjs';
import { colIndexToLetter, readSpreadsheet } from './office-xlsx.mjs';
import { readDocx } from './office-docx.mjs';
import { readPptx } from './office-pptx.mjs';

const requireCjs = createRequire(import.meta.url);
const pluginRoot = fileURLToPath(new URL('../', import.meta.url));
const ignoredDirectories = new Set([
  'node_modules', '.git', '.hg', '.svn', 'dist', 'build', '.next', '.venv', 'venv',
  '__pycache__', '.perf', '.mp-verify', '.studio-data', 'vendor',
]);
const ignoredExtensions = new Set(['.exe', '.dll', '.so', '.dylib', '.asar', '.sqlite', '.sqlite-wal', '.sqlite-shm', '.lock']);
const subtitleExtensions = new Set(['.srt', '.vtt']);

function relativePathOf(root, absolute) {
  return path.relative(root, absolute).split(path.sep).join('/');
}

async function* workspaceEntries(dir, includeHidden, depth) {
  let entries;
  try {
    entries = await fsp.readdir(dir, { withFileTypes: true });
  } catch {
    return;
  }
  entries.sort((a, b) => Number(b.isDirectory()) - Number(a.isDirectory()) || a.name.localeCompare(b.name, 'zh-CN'));

  for (const entry of entries) {
    if (!includeHidden && entry.name.startsWith('.') && entry.name !== '.env.example') continue;
    const absolute = path.join(dir, entry.name);
    if (entry.isDirectory() && !ignoredDirectories.has(entry.name)) {
      yield { name: entry.name, absolute, directory: true };
      if (depth > 0) yield* workspaceEntries(absolute, includeHidden, depth - 1);
    } else if (entry.isFile() && !ignoredExtensions.has(path.extname(entry.name).toLowerCase())) {
      yield { name: entry.name, absolute, directory: false };
    }
  }
}

function categoryFilter(categories) {
  if (categories == null || categories === '') return null;
  const names = Array.isArray(categories) ? categories : String(categories).split(',');
  return new Set(names.map((name) => String(name).trim().toLowerCase()).filter(Boolean));
}

function includesCategory(categories, category, filePath) {
  if (!categories || categories.has(category)) return true;
  const extension = path.extname(filePath).toLowerCase();
  return categories.has(extension.slice(1)) ||
    (subtitleExtensions.has(extension) && (categories.has('subtitle') || categories.has('subtitles')));
}

export async function scanWorkspaceFiles(rootDir, options = 600) {
  const legacy = typeof options !== 'object' || options === null;
  const { category, query, includeHidden = false, maxFiles = 600 } = legacy ? { maxFiles: options ?? 600 } : options;
  const workspaceRoot = canonicalizePath(rootDir);
  const files = [];
  const directories = [];
  const parents = new Map([[workspaceRoot, { children: directories }]]);
  const categories = categoryFilter(category);
  const needle = String(query ?? '').toLowerCase();

  if (maxFiles <= 0) return { workspaceRoot, files, directories };
  for await (const entry of workspaceEntries(workspaceRoot, includeHidden, legacy ? 5 : Infinity)) {
    const { name, absolute } = entry;
    const relativePath = relativePathOf(workspaceRoot, absolute);
    const parentPath = path.dirname(absolute);
    if (entry.directory) {
      const directory = { name, directoryPath: absolute, relativePath, fileCount: 0, children: [] };
      parents.get(parentPath).children.push(directory);
      parents.set(absolute, directory);
      continue;
    }
    const fileCategory = detectFileCategory(absolute);
    if (!includesCategory(categories, fileCategory, absolute) || !relativePath.toLowerCase().includes(needle)) continue;

    let stat;
    try {
      stat = await fsp.stat(absolute);
    } catch {
      continue;
    }
    files.push({
      name, filePath: absolute, relativePath, category: fileCategory,
      bytes: stat.size, mtimeMs: Math.round(stat.mtimeMs),
    });
    for (let dir = parentPath; dir !== workspaceRoot; dir = path.dirname(dir)) parents.get(dir).fileCount++;
    if (files.length >= maxFiles) break;
  }
  return { workspaceRoot, files, directories };
}

function cueTime(line) {
  const time = /^\s*(?:(\d+):)?(\d{2}):(\d{2})([.,]\d+)?\s+-->/.exec(line);
  return time ? Number(time[1] ?? 0) * 3600 + Number(time[2]) * 60 +
    Number(time[3]) + Number(time[4]?.replace(',', '.') ?? 0) : undefined;
}

function* textSegments(text, subtitle) {
  let line = 0;
  let timeSeconds;
  for (const value of text.split('\n')) {
    line++;
    if (subtitle) {
      if (!value.trim()) timeSeconds = undefined;
      else timeSeconds = cueTime(value) ?? timeSeconds;
    }
    yield { value, jump: { line, ...(timeSeconds !== undefined && { timeSeconds }) } };
  }
}

function* spreadsheetSegments(univerData) {
  for (const id of univerData.sheetOrder) {
    const sheet = univerData.sheets[id];
    for (const [row, cells] of Object.entries(sheet.cellData)) {
      for (const [column, cell] of Object.entries(cells)) {
        const jump = { sheet: sheet.name, address: colIndexToLetter(Number(column)) + (Number(row) + 1) };
        if (cell.v != null) yield { value: cell.v, jump };
        if (cell.f && cell.f !== cell.v) yield { value: cell.f, jump };
      }
    }
  }
}

function* officeText(value, jump) {
  for (const line of normalizeLf(value).split('\n')) yield { value: line, jump };
}

function* wordSegments(blocks) {
  for (const block of blocks) {
    const jump = { blockId: block.id };
    if (block.kind === 'table') {
      for (const row of block.rows) {
        for (const cell of row) yield* officeText(cell.text, jump);
      }
    } else {
      yield* officeText(block.text, jump);
    }
  }
}

function* slideSegments(slides) {
  for (const slide of slides) {
    const jump = { slideIndex: slide.index };
    for (const element of slide.elements) {
      if (element.type === 'table') {
        for (const row of element.rows) {
          for (const cell of row) yield* officeText(cell.text, jump);
        }
      } else if (element.text) {
        yield* officeText(element.text, jump);
      }
    }
    if (slide.notes) yield* officeText(slide.notes, jump);
  }
}

async function fileSegments(filePath, extension, category, decodeDocument) {
  if (extension === '.xlsx' || extension === '.xls') {
    return spreadsheetSegments((await readSpreadsheet(filePath)).univerData);
  }
  if (category === 'docx') return wordSegments((await readDocx(filePath)).blocks);
  if (category === 'pptx') return slideSegments((await readPptx(filePath)).deck.slides);
  const raw = await fsp.readFile(filePath);
  return textSegments(decodeDocument(raw, filePath).text, subtitleExtensions.has(extension));
}

function snippetAt(line, offset) {
  if (line.length <= 180) return line;
  const start = Math.max(0, Math.min(line.length - 180, offset - 60));
  const end = start + 180;
  return (start > 0 ? '…' : '') + line.slice(start, end) + (end < line.length ? '…' : '');
}

export async function searchWorkspaceContent(rootDir, {
  query, caseSensitive = false, regex = false, categories = null, maxResults = 100,
} = {}) {
  if (typeof query !== 'string' || !query.length) throw studioError('STUDIO_BAD_REQUEST', 'A search query is required.');
  const limit = Number(maxResults);
  if (!Number.isSafeInteger(limit) || limit < 0) throw studioError('STUDIO_BAD_REQUEST', 'maxResults must be a non-negative integer.');
  const pattern = regex ? query : query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  let matcher;
  try {
    matcher = new RegExp(pattern, caseSensitive ? 'u' : 'iu');
  } catch (error) {
    throw studioError('STUDIO_BAD_REQUEST', `Invalid search pattern: ${error.message}`);
  }

  const root = canonicalizePath(rootDir);
  const hits = [];
  if (!limit) return hits;
  if (!(await fsp.stat(root)).isDirectory()) throw studioError('STUDIO_BAD_REQUEST', 'The workspace root must be a directory.');
  const filter = categoryFilter(categories);
  let codec;
  const decode = (raw, filePath) => {
    codec ??= requireCjs(path.join(resolveMarkpilotRoot(pluginRoot), 'host', 'text-codec.js'));
    return codec.decodeDocument(raw, filePath);
  };

  for await (const { absolute, directory } of workspaceEntries(root, false, Infinity)) {
    if (directory) continue;
    const category = detectFileCategory(absolute);
    if (category === 'media' || !includesCategory(filter, category, absolute)) continue;
    const rel = relativePathOf(root, absolute);
    const extension = path.extname(absolute).toLowerCase();
    let segments;
    try {
      segments = await fileSegments(absolute, extension, category, decode);
    } catch {
      // A binary text candidate, corrupt Office file or disappearing entry has no searchable text.
      continue;
    }
    for (const { value, jump } of segments) {
      const text = String(value ?? '');
      const match = matcher.exec(text);
      if (!match) continue;
      hits.push({
        filePath: absolute,
        relativePath: rel,
        category,
        snippet: snippetAt(text, match.index),
        jump: { ...jump, ...(jump.line != null && { column: match.index + 1 }) },
      });
      if (hits.length >= limit) return hits;
    }
  }
  return hits;
}
