import fsp from 'node:fs/promises';
import path from 'node:path';
import JSZip from 'jszip';
import mammoth from 'mammoth';
import { canonicalizePath, makeRevision, normalizeLf, sha256Hex, studioError, writeFileAtomic } from './live-hub.mjs';
import { generateFreshDocxBuffer, readDocx } from './office-docx.mjs';
import { colIndexToLetter, readSpreadsheet } from './office-xlsx.mjs';

function findUnescaped(text, token, start) {
  for (let i = start; i < text.length; i++) {
    if (text[i] === '\\') i++;
    else if (text.startsWith(token, i)) return i;
  }
  return -1;
}

function linkAt(text, start) {
  const image = text.startsWith('![', start);
  const opening = start + (image ? 1 : 0);
  if (text[opening] !== '[') return null;
  let labelEnd = opening;
  let depth = 1;
  while (depth && ++labelEnd < text.length) {
    if (text[labelEnd] === '\\') labelEnd++;
    else if (text[labelEnd] === '[') depth++;
    else if (text[labelEnd] === ']') depth--;
  }
  if (depth || text[labelEnd + 1] !== '(') return null;
  const from = labelEnd + 2;
  let end = from;
  depth = 1;
  for (; end < text.length; end++) {
    if (text[end] === '\\') end++;
    else if (text[end] === '<' && end === from) {
      const closer = findUnescaped(text, '>', end + 1);
      if (closer < 0) return null;
      end = closer;
    } else if (text[end] === '(') depth++;
    else if (text[end] === ')' && --depth === 0) break;
  }
  if (depth) return null;
  const target = text.slice(from, end).trim();
  const href = (target.startsWith('<')
    ? target.slice(1, target.indexOf('>'))
    : target.replace(/\s+["'].*["']$/, '')).replace(/\\([()<>\s\\])/g, '$1');
  return { image, href, label: text.slice(opening + 1, labelEnd), end: end + 1 };
}

function markdownRuns(text, style = {}) {
  const runs = [];
  let plain = '';
  const flush = () => {
    if (plain) runs.push({ text: plain, ...style });
    plain = '';
  };
  for (let i = 0; i < text.length;) {
    const char = text[i];
    if (char === '\\' && /[!"#$%&'()*+,\-./:;<=>?@[\\\]^_`{|}~]/.test(text[i + 1] || '')) {
      plain += text[i + 1];
      i += 2;
      continue;
    }
    if (char === '`') {
      const marker = /^`+/.exec(text.slice(i))[0];
      let end = i + marker.length;
      while ((end = text.indexOf(marker, end)) >= 0) {
        if (text[end - 1] !== '`' && text[end + marker.length] !== '`') break;
        end += marker.length;
      }
      if (end >= 0) {
        flush();
        let code = text.slice(i + marker.length, end).replace(/\n/g, ' ');
        if (code.startsWith(' ') && code.endsWith(' ') && code.trim()) code = code.slice(1, -1);
        runs.push({ text: code, ...style, style: 'CodeChar', fontFamily: 'Consolas', shading: '#F1F5F9' });
        i = end + marker.length;
        continue;
      }
    }
    const link = char === '[' || char === '!' ? linkAt(text, i) : null;
    if (link?.href) {
      flush();
      const localImage = /^(?:data:image\/|file:|[a-z]:[\\/])/i.test(link.href) ||
        !/^(?:[a-z][a-z0-9+.-]*:|\/\/)/i.test(link.href);
      if (link.image && localImage) {
        let source = link.href;
        if (!/^(data:|file:)/i.test(source)) {
          try { source = decodeURIComponent(source); } catch { /* Preserve literal percent signs in paths. */ }
        }
        runs.push({ kind: 'image', dataUrl: source, alt: link.label });
      } else {
        runs.push(...markdownRuns(link.label || link.href, { ...style, color: '#2563EB', underline: true, href: link.href }));
      }
      i = link.end;
      continue;
    }
    const marker = /^(\*{1,3}|_{1,3}|~~)/.exec(text.slice(i))?.[0];
    if (marker && !/\s/.test(text[i + marker.length] || ' ') &&
        (char !== '_' || !/[\p{L}\p{N}]/u.test(text[i - 1] || ''))) {
      let end = findUnescaped(text, marker, i + marker.length);
      if (marker.length === 2 && marker !== '~~' && text[end + 2] === char) end++;
      if (end > i + marker.length && !/\s/.test(text[end - 1])) {
        flush();
        const format = marker === '~~' ? { strikeout: true } :
          { ...(marker.length >= 2 ? { bold: true } : {}), ...(marker.length !== 2 ? { italic: true } : {}) };
        runs.push(...markdownRuns(text.slice(i + marker.length, end), { ...style, ...format }));
        i = end + marker.length;
        continue;
      }
    }
    plain += char;
    i++;
  }
  flush();
  return runs;
}

function splitTableRow(line) {
  const cells = [];
  let cell = '';
  let code = 0;
  const trimmed = line.trim();
  for (let i = 0; i < trimmed.length; i++) {
    const char = trimmed[i];
    if (char === '\\' && i + 1 < trimmed.length) cell += char + trimmed[++i];
    else if (char === '`') {
      const ticks = /^`+/.exec(trimmed.slice(i))[0];
      if (code === ticks.length) code = 0;
      else if (!code) code = ticks.length;
      cell += ticks;
      i += ticks.length - 1;
    } else if (char === '|' && !code) {
      cells.push(cell.trim());
      cell = '';
    } else cell += char;
  }
  cells.push(cell.trim());
  if (trimmed.startsWith('|')) cells.shift();
  if (trimmed.endsWith('|') && !cells.at(-1)) cells.pop();
  return cells;
}

const FENCE = /^ {0,3}(`{3,}|~{3,})(.*)$/;
const HEADING = /^ {0,3}(#{1,6})(?:\s+(.*)|$)/;
const LIST = /^([ \t]*)([-+*]|\d+[.)])[ \t]+(.*)$/;
const PAGE_BREAK = /^\s*<!--\s*page break\s*-->\s*$/i;

function tableAlignments(lines, i) {
  if (!lines[i]?.includes('|') || !lines[i + 1]) return null;
  const headings = splitTableRow(lines[i]);
  const delimiters = splitTableRow(lines[i + 1]);
  if (!delimiters.length || headings.length !== delimiters.length ||
      !delimiters.every((cell) => /^:?-+:?$/.test(cell))) return null;
  return delimiters.map((cell) => cell.startsWith(':') && cell.endsWith(':') ? 'center' :
    cell.endsWith(':') ? 'right' : 'left');
}

function markdownParagraph(text, attributes = {}, style) {
  const runs = markdownRuns(text, style);
  return { kind: 'paragraph', ...attributes, text: runs.map((run) => run.text || '').join(''), runs };
}

function markdownBlocks(source) {
  const lines = normalizeLf(source).replace(/^\uFEFF/, '').split('\n');
  const blocks = [];
  const indents = [];
  const types = [];
  for (let i = 0; i < lines.length;) {
    const line = lines[i];
    if (!line.trim()) {
      i++;
      continue;
    }
    const list = LIST.exec(line);
    if (list) {
      const indent = list[1].replace(/\t/g, '    ').length;
      while (indents.length && indent < indents.at(-1)) { indents.pop(); types.pop(); }
      if (!indents.length || indent > indents.at(-1)) indents.push(indent);
      const level = indents.length - 1;
      const listType = /^\d/.test(list[2]) ? 'ol' : 'ul';
      const listStart = listType === 'ol' && types[level] !== 'ol' ? parseInt(list[2], 10) : undefined;
      types[level] = listType;
      const content = [list[3]];
      i++;
      while (i < lines.length && lines[i].trim() && !LIST.test(lines[i]) &&
             /^\s+/.exec(lines[i])?.[0].replace(/\t/g, '    ').length > indent && !FENCE.test(lines[i])) {
        content.push(lines[i++].trim());
      }
      blocks.push(markdownParagraph(content.join(' '), {
        style: 'ListParagraph', isList: true, listType, listLevel: level, ...(listStart ? { listStart } : {}),
      }));
      continue;
    }
    indents.length = 0;
    types.length = 0;
    const fence = FENCE.exec(line);
    const heading = HEADING.exec(line);
    const alignments = tableAlignments(lines, i);
    if (fence) {
      const closing = new RegExp(`^ {0,3}${fence[1][0]}{${fence[1].length},}[ \\t]*$`);
      const body = [];
      i++;
      while (i < lines.length && !closing.test(lines[i])) body.push(lines[i++]);
      if (i < lines.length) i++;
      const text = body.join('\n');
      blocks.push({
        kind: 'paragraph', style: 'CodeBlock', text, backgroundColor: '#F1F5F9',
        runs: [{ text, fontFamily: 'Consolas', size: 10 }],
      });
    } else if (heading) {
      blocks.push(markdownParagraph((heading[2] || '').replace(/\s+#+\s*$/, ''), { headingLevel: heading[1].length }));
      i++;
    } else if (PAGE_BREAK.test(line)) {
      blocks.push({ kind: 'pageBreak' });
      i++;
    } else if (alignments) {
      const makeRow = (row, bold) => alignments.map((align, col) => {
        const paragraph = markdownParagraph((row[col] || '').replace(/<br\s*\/?>/gi, '\n'), { align }, bold ? { bold: true } : {});
        return { text: paragraph.text, align, paragraphs: [paragraph], ...(bold ? { backgroundColor: '#F1F5F9' } : {}) };
      });
      const rows = [makeRow(splitTableRow(line), true)];
      i += 2;
      while (lines[i]?.trim() && lines[i].includes('|') && !HEADING.test(lines[i]) && !LIST.test(lines[i])) {
        rows.push(makeRow(splitTableRow(lines[i++]), false));
      }
      blocks.push({ kind: 'table', rows });
    } else if (/^ {0,3}(?:=+|-+)[ \t]*$/.test(lines[i + 1] || '')) {
      blocks.push(markdownParagraph(line.trim(), { headingLevel: lines[i + 1].trim()[0] === '=' ? 1 : 2 }));
      i += 2;
    } else {
      const paragraph = [line.trim()];
      i++;
      while (lines[i]?.trim() && !HEADING.test(lines[i]) && !FENCE.test(lines[i]) && !LIST.test(lines[i]) &&
             !PAGE_BREAK.test(lines[i]) && !tableAlignments(lines, i)) paragraph.push(lines[i++].trim());
      blocks.push(markdownParagraph(paragraph.join(' ')));
    }
  }
  return blocks;
}

function requiredPath(value, name) {
  if (typeof value !== 'string' || !value.trim() || value.includes('\0')) {
    throw studioError('STUDIO_BAD_REQUEST', `A valid ${name} is required.`);
  }
  return canonicalizePath(value);
}

export async function convertMarkdownToDocx({ markdownPath, markdownText, outputPath, title, headerText, footerText }) {
  const target = requiredPath(outputPath, 'outputPath');
  const source = markdownPath == null ? null : requiredPath(markdownPath, 'markdownPath');
  if (target === source) throw studioError('STUDIO_BAD_REQUEST', 'The Word output must differ from the Markdown source.');
  if (markdownText != null && typeof markdownText !== 'string') {
    throw studioError('STUDIO_BAD_REQUEST', 'markdownText must be a string.');
  }
  if (markdownText == null && !source) throw studioError('STUDIO_BAD_REQUEST', 'Provide markdownPath or markdownText.');
  const blocks = markdownBlocks(markdownText ?? await fsp.readFile(source, 'utf8'));
  if (title && !(blocks[0]?.headingLevel === 1 && blocks[0].text === title)) {
    blocks.unshift({ kind: 'paragraph', headingLevel: 1, text: String(title) });
  }
  const bytes = await generateFreshDocxBuffer(blocks, {
    title, headerText, footerText, imageBaseDir: path.dirname(source || target),
  });
  await writeFileAtomic(target, bytes);
  return { outputPath: target, bytes: bytes.length, revision: makeRevision('docx', bytes) };
}

function escapeMarkdown(text) {
  return String(text ?? '').replace(/[\\`*_[\]<>]/g, '\\$&');
}

function markdownDestination(target) {
  const escaped = String(target).replace(/[\r\n]/g, '').replace(/</g, '%3C').replace(/>/g, '%3E');
  return /[\s()]/.test(escaped) ? `<${escaped}>` : escaped;
}

function codeFence(text, minimum) {
  return '`'.repeat(Math.max(minimum, ...[...text.matchAll(/`+/g)].map((match) => match[0].length + 1)));
}

function formatRun(run) {
  const source = String(run.text ?? '');
  if (!source.trim()) return source;
  const left = /^\s*/.exec(source)[0];
  const right = /\s*$/.exec(source)[0];
  const middle = source.slice(left.length, source.length - right.length);
  let text = escapeMarkdown(middle).replace(/\n/g, '  \n');
  if (/^(?:CodeChar|Code|InlineCode|VerbatimChar)$/i.test(run.style)) {
    const ticks = codeFence(middle, 1);
    const pad = /^[` ]|[` ]$/.test(middle) ? ' ' : '';
    text = `${ticks}${pad}${middle}${pad}${ticks}`;
  }
  if (run.italic) text = `*${text}*`;
  if (run.bold) text = `**${text}**`;
  if (run.strikeout) text = `~~${text}~~`;
  if (run.underline && !run.href) text = `<u>${text}</u>`;
  return left + text + right;
}

function renderWordRuns(block, assets) {
  const runs = block.runs?.length ? block.runs : [
    { text: block.text || '' }, ...(block.images || []).map((image) => ({ ...image, kind: 'image' })),
  ];
  const fragments = [];
  for (const run of runs) {
    if (run.kind === 'image') {
      const asset = assets.get(run.zipPath);
      if (asset) fragments.push({ text: `![${escapeMarkdown(run.alt || '')}](${markdownDestination(asset.relativePath)})`, href: run.href });
    } else {
      const format = ['bold', 'italic', 'underline', 'strikeout', 'style'].map((key) => run[key] || '').join('|');
      const previous = fragments.at(-1);
      if (previous?.format === format && previous.href === run.href) previous.run.text += run.text || '';
      else fragments.push({ format, href: run.href, run: { ...run, text: run.text || '' } });
    }
  }
  let result = '';
  let hyperlink;
  let linkText = '';
  const flushLink = () => {
    if (hyperlink) result += `[${linkText}](${markdownDestination(hyperlink)})`;
    hyperlink = undefined;
    linkText = '';
  };
  for (const fragment of fragments) {
    const text = fragment.text ?? formatRun(fragment.run);
    if (fragment.href) {
      if (hyperlink !== fragment.href) flushLink();
      hyperlink = fragment.href;
      linkText += text;
    } else {
      flushLink();
      result += text;
    }
  }
  flushLink();
  return result;
}

function gfmTable(headers, rows, align = []) {
  const clean = (value) => String(value ?? '')
    .replace(/(\\*)\|/g, (_, slashes) => slashes + (slashes.length % 2 ? '|' : '\\|'))
    .replace(/(?: {2})?\r?\n/g, '<br>');
  const line = (row) => '| ' + headers.map((_, i) => clean(row[i])).join(' | ') + ' |';
  return [
    line(headers),
    line(headers.map((_, i) => align[i] === 'center' ? ':---:' : align[i] === 'right' ? '---:' : '---')),
    ...rows.map(line),
  ].join('\n');
}

function renderWordTable(block, assets) {
  const spans = new Map();
  const alignments = [];
  const rows = (block.rows || []).map((cells, rowIndex) => {
    const row = [];
    const fillSpans = () => {
      while (spans.has(row.length)) {
        const col = row.length;
        const { width, remaining } = spans.get(col);
        if (remaining > 1) spans.get(col).remaining--;
        else spans.delete(col);
        for (let i = 0; i < width; i++) row.push('');
      }
    };
    for (const cell of cells) {
      fillSpans();
      const width = cell.colspan || 1;
      if (cell.rowspan > 1) spans.set(row.length, { width, remaining: cell.rowspan - 1 });
      if (rowIndex === 0) alignments[row.length] = cell.align;
      row.push(cell.paragraphs?.length
        ? cell.paragraphs.map((p) => renderWordRuns(p, assets)).join('<br>')
        : escapeMarkdown(cell.text));
      for (let i = 1; i < width; i++) row.push('');
    }
    fillSpans();
    return row;
  });
  const width = Math.max(0, ...rows.map((r) => r.length));
  return width ? gfmTable(Array.from({ length: width }, (_, i) => rows[0]?.[i] || ''), rows.slice(1), alignments) : '';
}

function renderWordBlocks(blocks, assets) {
  const parts = [];
  const count = new Map();
  let list = [];
  const flushList = () => {
    if (list.length) parts.push(list.join('\n'));
    list = [];
    count.clear();
  };
  for (const block of blocks) {
    if (block.isList || block.listType) {
      const level = Math.min(8, Math.max(0, Number(block.listLevel) || 0));
      const key = `${block.listId ?? ''}:${level}`;
      const index = count.get(key) ?? (block.listStart || 1);
      count.set(key, index + 1);
      const text = renderWordRuns(block, assets).replace(/\n/g, `\n${' '.repeat(4 * level + 4)}`);
      list.push(`${' '.repeat(4 * level)}${block.listType === 'ol' ? index + '.' : '-'} ${text}`);
      continue;
    }
    flushList();
    if (block.kind === 'table') parts.push(renderWordTable(block, assets));
    else if (block.kind === 'pageBreak') parts.push('<!-- page break -->');
    else if (block.style === 'CodeBlock' || block.style === 'SourceCode') {
      const text = block.text || '';
      const fence = codeFence(text, 3);
      parts.push(`${fence}\n${text}\n${fence}`);
    } else {
      const prefix = block.headingLevel ? '#'.repeat(block.headingLevel) + ' ' : '';
      const text = renderWordRuns(block, assets);
      if (text || prefix) parts.push(prefix + text);
    }
  }
  flushList();
  return parts.length ? parts.join('\n\n') + '\n' : '';
}

async function extractWordAssets(rawBytes, directory) {
  const zip = await JSZip.loadAsync(rawBytes);
  const assets = new Map();
  for (const [name, entry] of Object.entries(zip.files)) {
    if (entry.dir || !name.startsWith('word/media/')) continue;
    const bytes = await entry.async('nodebuffer');
    const suffix = path.posix.extname(name).toLowerCase();
    const ext = /^\.[a-z0-9]+$/.test(suffix) ? suffix : '.bin';
    const stem = path.posix.basename(name, suffix).replace(/[^a-z0-9_-]/gi, '_').slice(0, 50) || 'image';
    const fileName = `${stem}-${sha256Hex(bytes).slice(0, 16)}${ext}`;
    const filePath = path.join(directory, 'assets', fileName);
    await writeFileAtomic(filePath, bytes);
    assets.set(name, { filePath, relativePath: `assets/${fileName}`, bytes: bytes.length });
  }
  return assets;
}

export async function convertDocxToMarkdown({ docxPath, outputPath, includeHtml = false }) {
  const source = requiredPath(docxPath, 'docxPath');
  const target = outputPath == null ? undefined : requiredPath(outputPath, 'outputPath');
  if (target === source) throw studioError('STUDIO_BAD_REQUEST', 'The Markdown output must differ from the source document.');
  const { rawBytes, blocks } = await readDocx(source);
  const preview = includeHtml ? await mammoth.convertToHtml({ buffer: rawBytes }, {
    externalFileAccess: false,
    styleMap: ["p[style-name='Code Block'] => pre:fresh", "r[style-name='Inline Code'] => code"],
  }) : null;
  const assets = await extractWordAssets(rawBytes, path.dirname(target || source));
  const markdown = renderWordBlocks(blocks, assets);
  if (target) await writeFileAtomic(target, Buffer.from(markdown, 'utf8'));
  return {
    docxPath: source, outputPath: target, markdown, assets: [...assets.values()],
    ...(preview ? { html: preview.value, messages: preview.messages } : {}),
  };
}

function spreadsheetRows(sheet, window) {
  const entries = Object.entries(sheet.cellData || {}).flatMap(([r, row]) => {
    const cells = Object.entries(row).filter(([, cell]) => cell.v != null || cell.f);
    return cells.length ? [{ row: Number(r), cells }] : [];
  }).sort((a, b) => a.row - b.row);
  const start = window?.startColumn ?? 0;
  let end = window?.endColumn ?? -1;
  if (!window) {
    for (const { cells } of entries) for (const [c] of cells) end = Math.max(end, Number(c));
  }
  const rows = entries.map(({ cells }) => {
    const row = Array(end - start + 1).fill(null);
    for (const [c, cell] of cells) row[Number(c) - start] = cell.v ?? cell.f ?? null;
    return row;
  });
  const headers = (rows[0] || []).map((value, i) => value == null || value === '' ? colIndexToLetter(start + i) : String(value));
  return { name: sheet.name, headers, rows, rowNumbers: entries.map(({ row }) => row + 1) };
}

export async function convertSpreadsheetToMarkdown({ filePath, sheet, range }) {
  const source = requiredPath(filePath, 'filePath');
  const { univerData } = await readSpreadsheet(source, { sheet, range, maxRows: 1 });
  const window = univerData.readWindow?.range;
  const sheets = univerData.sheetOrder.map((id) => spreadsheetRows(univerData.sheets[id], window));
  const markdown = sheets.map(({ name, headers, rows }) => {
    const table = headers.length ? gfmTable(headers.map(escapeMarkdown), rows.slice(1).map((row) => row.map(escapeMarkdown))) : '';
    return sheets.length > 1 ? `### ${escapeMarkdown(name)}\n\n${table}` : table;
  }).filter(Boolean).join('\n\n');
  return { filePath: source, markdown: markdown ? markdown + '\n' : '', rows: sheets[0]?.rows || [], sheets };
}
