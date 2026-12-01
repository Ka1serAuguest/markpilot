#!/usr/bin/env node
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import { fileURLToPath } from 'node:url';
import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  ListToolsRequestSchema,
  CallToolRequestSchema,
  ListResourcesRequestSchema,
  ReadResourceRequestSchema,
} from '@modelcontextprotocol/sdk/types.js';

import {
  StudioHub,
  applyMarkdownMutation,
  assertBaseRevision,
  canonicalizePath,
  detectFileCategory,
  extractMarkdownStructure,
  makeRevision,
  normalizeLf,
  studioError,
  writeFileAtomic,
} from './live-hub.mjs';
import { StudioDaemon } from './studio-daemon.mjs';
import { scanWorkspaceFiles, searchWorkspaceContent } from './workspace-index.mjs';
import { readSpreadsheet, applyAiSpreadsheetEdits } from './office-xlsx.mjs';
import { readDocx, applyAiDocxEdits } from './office-docx.mjs';
import { readPptx, applyAiPptxEdits } from './office-pptx.mjs';
import { convertMarkdownToDocx, convertDocxToMarkdown, convertSpreadsheetToMarkdown } from './doc-convert.mjs';
import {
  probeMedia, captureVideoFrame, clipVideoSegment, findSidecarSubtitles, parseSubtitles, extractAudioWaveform,
} from './media-tools.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const DEFAULT_PLUGIN_ROOT = path.resolve(__dirname, '..');

function parseCliArgs(argv) {
  const out = {};
  for (const arg of argv) {
    if (arg.startsWith('--plugin-root=')) out.pluginRoot = arg.slice('--plugin-root='.length);
    else if (arg.startsWith('--data-dir=')) out.dataDir = arg.slice('--data-dir='.length);
    else if (arg.startsWith('--workspace=')) out.workspace = arg.slice('--workspace='.length);
    else if (arg.startsWith('--port=')) out.port = Number(arg.slice('--port='.length));
  }
  return out;
}

function resolveSensibleDefaultWorkspace(explicitWs, pluginRootDir) {
  if (explicitWs) return path.resolve(explicitWs);
  const cwd = path.resolve(process.cwd());
  const home = path.resolve(os.homedir());
  const cwdNorm = cwd.replace(/\\/g, '/').toLowerCase();
  const pluginNorm = path.resolve(pluginRootDir).replace(/\\/g, '/').toLowerCase();
  const isGenericLaunchDir =
    cwd === home ||
    cwd === path.parse(cwd).root ||
    cwdNorm === 'c:/windows/system32' ||
    cwdNorm === pluginNorm ||
    cwdNorm.includes('/.gemini/config/plugins/') ||
    cwdNorm.includes('/appdata/local/programs/antigravity');

  if (!isGenericLaunchDir) return cwd;

  const demoCandidates = [
    path.resolve(pluginRootDir, '..', 'demo-workspace'),
    'E:\\agy\\markpilot-studio\\demo-workspace',
    path.join(home, '.gemini', 'antigravity', 'scratch', 'markpilot-demo'),
    path.join(home, '.gemini', 'antigravity', 'scratch'),
  ];
  for (const cand of demoCandidates) {
    if (fs.existsSync(cand)) return cand;
  }
  return cwd;
}

const cli = parseCliArgs(process.argv.slice(2));
const pluginRoot = path.resolve(cli.pluginRoot || process.env.STUDIO_PLUGIN_ROOT || DEFAULT_PLUGIN_ROOT);
const dataDir = path.resolve(
  cli.dataDir ||
  process.env.STUDIO_DATA_DIR ||
  path.join(os.homedir(), '.gemini', 'antigravity-markpilot-studio')
);
const defaultWorkspace = resolveSensibleDefaultWorkspace(cli.workspace || process.env.STUDIO_WORKSPACE, pluginRoot);

export const APP_URI = 'ui://markpilot-studio/app.html';

const MAX_TOOL_RESULT_BYTES = 1023 * 1024;
const TOOL_ERROR_STATUS = {
  STUDIO_BAD_REQUEST: 400,
  STUDIO_FORBIDDEN: 403,
  ENOENT: 404, STUDIO_FILE_NOT_FOUND: 404, MP_FILE_MISSING: 404,
  STUDIO_STALE_REVISION: 409, STUDIO_ROLLBACK_CONFLICT: 409,
  EEXIST: 409, ENOTEMPTY: 409, MP_LIVE_STALE: 409, MP_FILE_CONFLICT: 409, MP_SAVE_BUSY: 409,
  MP_BINARY: 422, MP_ENCODING: 422,
};

const MARKDOWN_EDIT_PROPERTIES = {
  fromLine: { type: 'integer', description: '1-based start line to replace (inclusive).' },
  toLine: { type: 'integer', description: '1-based end line to replace (inclusive).' },
  oldString: { type: 'string', description: 'Exact substring to replace.' },
  newString: { type: 'string', description: 'Replacement Markdown/LaTeX content.' },
  appendString: { type: 'string', description: 'Markdown content to append at the end of the file.' },
  heading: { type: 'string', description: 'Heading title, slug, or ATX heading such as "## Design".' },
  headingLevel: { type: 'integer', minimum: 1, maximum: 6, description: 'Restrict the heading lookup to this level.' },
  sectionMode: {
    type: 'string', enum: ['replace', 'append', 'prepend', 'insertAfter'],
    description: 'Edit the matched heading section. Defaults to replace (include a leading # in newString to replace the heading too).',
  },
  replaceAll: { type: 'boolean', description: 'Replace every non-overlapping occurrence of oldString.' },
};

const WORD_FIND_REPLACE_PROPERTIES = {
  find: { type: 'string', description: 'Literal, non-empty text to find in paragraphs and table cells.' },
  replace: { type: 'string', description: 'Replacement text. Defaults to an empty string.' },
  matchCase: { type: 'boolean', description: 'Match case (default false).' },
};

const SLIDE_ELEMENT_SCHEMA = {
  type: 'object',
  properties: {
    id: { type: 'string', description: 'Element ID from the slide. Omit when defining a new element.' },
    type: { type: 'string', description: 'text, shape, connector, image, or table.' },
    shapeType: { type: 'string', description: 'rect, roundRect, ellipse, triangle, line, arrow, rightArrow, diamond, chevron, callout, or star.' },
    geometry: { type: 'string', description: 'Optional DrawingML preset geometry, such as hexagon or star8.' },
    connector: { type: 'boolean', description: 'Write a line as a connector. flipH and flipV set its direction.' },
    flipH: { description: 'Flip the connector horizontally.' },
    flipV: { description: 'Flip the connector vertically.' },
    x: { description: 'Left edge in stage pixels.' },
    y: { description: 'Top edge in stage pixels.' },
    w: { description: 'Width in stage pixels.' },
    h: { description: 'Height in stage pixels.' },
    rotate: { description: 'Rotation in degrees.' },
    text: { description: 'Plain text or the textual mirror of the runs.' },
    paragraphs: {
      type: 'array', items: { type: 'object' },
      description: 'Rich text paragraphs with runs [{ text, bold?, italic?, color?, fontSize?, fontFamily? }], alignment and bullet or numbering properties.',
    },
    rows: { type: 'array', items: { type: 'array' }, description: 'Table cells as strings or objects with text, bold, color, and fill.' },
    src: { type: 'string', description: 'Image data URL or local file path.' },
    style: {
      type: 'object',
      description: 'Shape fill, stroke, strokeWidth, color, fontSize, fontFamily, bold, italic, align, borderRadius, beginArrowType, and endArrowType.',
    },
  },
};

function requirePath(value, name = 'filePath') {
  if (typeof value !== 'string' || !value.trim() || value.includes('\0')) {
    throw studioError('STUDIO_BAD_REQUEST', `A valid ${name} is required.`);
  }
  return canonicalizePath(value);
}

async function ifExists(read) {
  try {
    return await read();
  } catch (error) {
    if (error.code === 'ENOENT') return null;
    throw error;
  }
}

function limitToolResult(result) {
  const fits = (value) => Buffer.byteLength(JSON.stringify(value)) < MAX_TOOL_RESULT_BYTES;
  if (fits(result)) return result;

  const suffix = '\n[Response truncated. Request a smaller selection or read the output file when available.]';
  const block = { type: 'text', text: suffix };
  const limited = { ...result, content: [block] };
  if (result.structuredContent && !fits(limited)) {
    const truncatedFields = Object.keys(result.structuredContent);
    limited.structuredContent = { truncatedFields };
    const fields = Object.entries(result.structuredContent).map(([key, value]) => ({
      key, value, bytes: Buffer.byteLength(JSON.stringify(value) ?? ''),
    }));
    fields.sort((a, b) => a.bytes - b.bytes);
    for (const { key, value } of fields) {
      limited.structuredContent[key] = value;
      if (fits(limited)) truncatedFields.splice(truncatedFields.indexOf(key), 1);
      else delete limited.structuredContent[key];
    }
  }

  const text = result.content[0].text;
  let low = 0;
  let high = Math.min(text.length, MAX_TOOL_RESULT_BYTES);
  while (low < high) {
    const mid = Math.ceil((low + high) / 2);
    block.text = text.slice(0, mid) + suffix;
    if (fits(limited)) low = mid;
    else high = mid - 1;
  }
  block.text = text.slice(0, low).replace(/[\uD800-\uDBFF]$/, '') + suffix;
  return limited;
}

function formatNumberedLines(text, fromLine = 1, toLine = 250) {
  const all = normalizeLf(text).split('\n');
  const start = Math.max(1, Number(fromLine) || 1);
  const end = Math.min(all.length, Number(toLine) || Math.min(all.length, start + 249));
  const slice = [];
  for (let ln = start; ln <= end; ln++) {
    slice.push(`${String(ln).padStart(4, ' ')} | ${all[ln - 1]}`);
  }
  return {
    totalLines: all.length,
    startLine: start,
    endLine: end,
    hasMore: end < all.length,
    formatted: slice.join('\n'),
  };
}

function applyTextRangeMutation(beforeText, { fromLine, toLine, newString, oldString, appendString }) {
  const src = normalizeLf(beforeText);
  if (typeof appendString === 'string') {
    const sep = src.length > 0 && !src.endsWith('\n') ? '\n' : '';
    return src + sep + normalizeLf(appendString);
  }
  if (typeof oldString === 'string' && oldString.length > 0) {
    const needle = normalizeLf(oldString);
    const idx = src.indexOf(needle);
    if (idx === -1) {
      throw studioError('STUDIO_BAD_REQUEST', 'oldString was not found in the document. Re-read the file to get exact lines.');
    }
    return src.slice(0, idx) + normalizeLf(newString ?? '') + src.slice(idx + needle.length);
  }
  if (Number.isSafeInteger(fromLine) && fromLine >= 1) {
    const lines = src.split('\n');
    const end = Number.isSafeInteger(toLine) && toLine >= fromLine ? toLine : fromLine;
    if (fromLine > lines.length + 1) {
      throw studioError('STUDIO_BAD_REQUEST', `fromLine ${fromLine} exceeds document length (${lines.length} lines)`);
    }
    const replacement = normalizeLf(newString ?? '').split('\n');
    const clampedEnd = Math.min(lines.length, end);
    lines.splice(fromLine - 1, Math.max(0, clampedEnd - fromLine + 1), ...replacement);
    return lines.join('\n');
  }
  if (typeof newString === 'string') {
    return normalizeLf(newString);
  }
  throw studioError('STUDIO_BAD_REQUEST', 'Provide either (fromLine, toLine, newString), (oldString, newString), or appendString.');
}

export async function createStudioMcpServer({
  customPluginRoot = pluginRoot,
  customDataDir = dataDir,
  customWorkspace = defaultWorkspace,
  preferredPort = cli.port || 0,
} = {}) {
  const hub = new StudioHub({ pluginRoot: customPluginRoot, dataDir: customDataDir });
  const daemon = new StudioDaemon({
    hub,
    pluginRoot: customPluginRoot,
    defaultWorkspace: customWorkspace,
    preferredPort,
  });
  await daemon.start();

  const recordEdit = (fileKind, edit, summary) => {
    const { filePath, baseRevision, revision, beforeBytes, afterBytes, beforePreview, afterPreview } = edit;
    const diff = hub.recordDiff({
      filePath, fileKind, actor: 'ai', summary, baseRevision, resultRevision: revision,
      beforeBytes, afterBytes, beforePreview, afterPreview,
    });
    daemon.watchFile(filePath);
    hub.broadcast({ type: 'file-updated', filePath, fileKind, actor: 'ai', revision, diffId: diff.id });
    return diff.id;
  };

  const editOffice = async (fileKind, apply, args, defaultSummary) => {
    const filePath = requirePath(args.filePath);
    return hub.withFileLock(filePath, async () => {
      if (!args.createIfMissing && !fs.existsSync(filePath)) {
        throw studioError('STUDIO_FILE_NOT_FOUND', `File does not exist: ${filePath} (pass createIfMissing: true to create it)`);
      }
      if (args.baseRevision) {
        const bytes = await ifExists(() => fsp.readFile(filePath));
        assertBaseRevision(filePath, args.baseRevision, bytes ? makeRevision(fileKind, bytes) : `rev1:${fileKind}:0:new`);
      }
      daemon.suppressWatch(filePath);
      const result = await apply({ ...args, filePath });
      const diffId = recordEdit(fileKind, result, args.summary || `${defaultSummary} ${path.basename(filePath)}`);
      return { ...result, diffId };
    });
  };

  const buildCspMeta = () => ({
    ui: {
      prefersBorder: false,
      csp: {
        resourceDomains: [daemon.origin],
        connectDomains: [daemon.origin, daemon.wsOrigin],
        frameDomains: [daemon.origin],
        baseUriDomains: [daemon.origin],
      },
    },
  });

  const buildShellHtml = async () => {
    const shellPath = path.join(customPluginRoot, 'web', 'dist', 'mcp-shell.html');
    const template = await fsp.readFile(shellPath, 'utf8');
    const bootstrap = {
      daemonOrigin: daemon.origin,
      baseUrl: daemon.baseUrl,
      wsUrl: daemon.wsUrl,
      workbenchUrl: daemon.workbenchUrl(),
      defaultWorkspace: daemon.defaultWorkspace,
    };
    const scriptTag = `<script>window.__STUDIO_BOOTSTRAP__ = ${JSON.stringify(bootstrap).replace(/</g, '\\u003c')};</script>`;
    return template.replace('<!--__STUDIO_BOOTSTRAP__-->', () => scriptTag);
  };

  const server = new Server(
    { name: 'markpilot-studio', version: '1.0.0' },
    {
      capabilities: {
        tools: {},
        resources: {},
      },
    }
  );

  server.setRequestHandler(ListResourcesRequestSchema, async () => ({
    resources: [
      {
        uri: APP_URI,
        name: 'MarkPilot Studio Workbench',
        description: 'Human + AI Co-Editing Studio for Markdown/LaTeX/Mermaid, Code, Excel, Word, PPT, and Streaming Video.',
        mimeType: 'text/html;profile=mcp-app',
        _meta: buildCspMeta(),
      },
    ],
  }));

  server.setRequestHandler(ReadResourceRequestSchema, async (req) => {
    if (req.params.uri !== APP_URI) {
      throw new Error(`Unknown resource URI: ${req.params.uri}`);
    }
    const html = await buildShellHtml();
    return {
      contents: [
        {
          uri: APP_URI,
          mimeType: 'text/html;profile=mcp-app',
          text: html,
          _meta: buildCspMeta(),
        },
      ],
    };
  });

  const PANE_META = {
    ui: {
      resourceUri: APP_URI,
      visibility: ['model', 'app'],
    },
    'com.google.antigravity/ui': {
      entrypoints: [
        { type: 'aux_pane', title: 'MarkPilot Studio' },
        { type: 'global', title: 'MarkPilot Studio' },
      ],
    },
  };

  const APP_ONLY_META = {
    ui: {
      visibility: ['app'],
    },
  };

  server.setRequestHandler(ListToolsRequestSchema, async () => ({
    tools: [
      {
        name: 'studio_open',
        title: 'MarkPilot Studio',
        description:
          'Open MarkPilot Studio in Antigravity side pane or full-screen workbench. Supports Markdown (.md with LaTeX & Mermaid), multi-language Code/Text, Excel (.xlsx/.csv/.tsv), Word (.docx), PowerPoint (.pptx), and Video/Audio (.mp4/.webm/.mkv/.mp3/.wav). All arguments are optional.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Optional absolute path of the file to open in Studio.' },
            workspaceRoot: { type: 'string', description: 'Optional workspace directory to browse in the Studio file tree.' },
            line: { type: 'integer', description: 'Optional 1-based line number to jump to (Markdown / Code).' },
            sheet: { type: 'string', description: 'Optional worksheet name to focus (Excel).' },
            range: { type: 'string', description: 'Optional A1 cell range to highlight (Excel, e.g. "B2:F10").' },
            slideIndex: { type: 'integer', description: 'Optional 1-based slide index to select (PowerPoint).' },
            timeSeconds: { type: 'number', description: 'Optional playback timestamp in seconds to seek to (Video/Audio).' },
          },
        },
        _meta: PANE_META,
      },
      {
        name: 'studio_inspect_workspace',
        title: 'Inspect Studio Workspace Files',
        description: 'List Markdown, Office (.xlsx/.docx/.pptx), Code, and Video/Audio files in a workspace directory plus recent Studio Diff history.',
        inputSchema: {
          type: 'object',
          properties: {
            workspaceRoot: { type: 'string', description: 'Absolute directory path to inspect (defaults to active workspace).' },
          },
        },
      },
      {
        name: 'studio_search_workspace',
        title: 'Search Workspace Content',
        description: 'Search disk content across Markdown, code, spreadsheets, Word, PowerPoint, and sidecar subtitles. Results include jump coordinates.',
        inputSchema: {
          type: 'object',
          properties: {
            query: { type: 'string', description: 'Text to find or a regular expression when regex is enabled.' },
            workspaceRoot: { type: 'string', description: 'Absolute directory to search (defaults to the active workspace).' },
            categories: {
              anyOf: [{ type: 'array', items: { type: 'string' } }, { type: 'string' }],
              description: 'Category or extension filters such as markdown, code, xlsx, docx, pptx, or subtitles. Accepts a list or comma-separated string.',
            },
            caseSensitive: { type: 'boolean' },
            regex: { type: 'boolean' },
            maxResults: { type: 'integer', minimum: 0, maximum: 500, description: 'Maximum hits to return (default 100).' },
          },
          required: ['query'],
        },
      },
      {
        name: 'studio_read_markdown',
        title: 'Read Markdown Document (Live Room Aware)',
        description: 'Read Markdown from the active collaborative room or disk, with its revision, numbered lines, frontmatter, heading spans, and math and Mermaid block counts.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute path to the .md file.' },
            fromLine: { type: 'integer', description: '1-based start line (default 1).' },
            toLine: { type: 'integer', description: '1-based end line (default 250).' },
          },
          required: ['filePath'],
        },
      },
      {
        name: 'studio_edit_markdown',
        title: 'Co-Edit Markdown Document Live',
        description:
          'Apply a version-guarded line, find-and-replace, heading-section, or batch edit to Markdown. Updates active MarkPilot CM6 rooms and records one undoable Diff entry per changed document.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute path to the .md file.' },
            baseRevision: { type: 'string', description: 'Optional revision token from studio_read_markdown for optimistic concurrency.' },
            createIfMissing: { type: 'boolean', description: 'Create the .md file if it does not exist yet.' },
            ...MARKDOWN_EDIT_PROPERTIES,
            edits: {
              type: 'array',
              items: { type: 'object', properties: MARKDOWN_EDIT_PROPERTIES },
              description: 'Batch of non-overlapping mutations. All line and heading coordinates refer to the original document.',
            },
            summary: { type: 'string', description: 'Short summary shown in the Studio Multi-Round Diff Ledger.' },
          },
          required: ['filePath'],
        },
      },
      {
        name: 'studio_read_code',
        title: 'Read Code / Text File',
        description: 'Read a code, LaTeX, JSON, YAML, or plain text file with numbered lines and revision token.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute file path.' },
            fromLine: { type: 'integer', description: '1-based start line (default 1).' },
            toLine: { type: 'integer', description: '1-based end line (default 250).' },
          },
          required: ['filePath'],
        },
      },
      {
        name: 'studio_edit_code',
        title: 'Co-Edit Code / Text File with Diff Ledger',
        description: 'Edit a code or plain text file by line range or exact oldString->newString, push live update + inline Diff to Studio, and record a rollback snapshot.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute file path.' },
            baseRevision: { type: 'string', description: 'Optional revision token from studio_read_code.' },
            createIfMissing: { type: 'boolean', description: 'Create file if missing.' },
            fromLine: { type: 'integer', description: '1-based start line (inclusive).' },
            toLine: { type: 'integer', description: '1-based end line (inclusive).' },
            oldString: { type: 'string', description: 'Exact text snippet to replace.' },
            newString: { type: 'string', description: 'Replacement code/text.' },
            appendString: { type: 'string', description: 'Text to append at EOF.' },
            summary: { type: 'string', description: 'Short summary for the Studio Diff Ledger.' },
          },
          required: ['filePath'],
        },
      },
      {
        name: 'studio_read_xlsx',
        title: 'Read Excel / CSV Spreadsheet',
        description: 'Read worksheet names, cell values, formulas, and Markdown previews, with optional sheet, A1 range, and row limits.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute path to .xlsx, .csv, or .tsv file.' },
            sheet: {
              anyOf: [{ type: 'string' }, { type: 'integer', minimum: 1 }],
              description: 'Worksheet name, ID, or 1-based position. Defaults to all sheets.',
            },
            range: { type: 'string', description: 'A1 selection such as B2:F10 or \'FY 2026\'!B2:F10. A sheet in the range takes precedence.' },
            maxRows: { type: 'integer', minimum: 1, description: 'Maximum preview rows per worksheet or range (default 40).' },
          },
          required: ['filePath'],
        },
      },
      {
        name: 'studio_edit_xlsx',
        title: 'Create or Edit Excel Spreadsheet (.xlsx / .csv)',
        description:
          'Write Excel formulas, values, styles, and tables. Manage sheets, row heights, column widths, freeze panes, filters, and cleared ranges, then refresh the open workbook.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute path to .xlsx or .csv file.' },
            baseRevision: { type: 'string', description: 'Optional revision token from studio_read_xlsx.' },
            createIfMissing: { type: 'boolean', description: 'Create a new .xlsx file if it does not exist.' },
            sheetName: { type: 'string', description: 'Default target worksheet name (e.g. "Sheet1").' },
            addSheets: { type: 'array', items: { type: 'string' }, description: 'Worksheet names to add.' },
            deleteSheets: { type: 'array', items: { type: 'string' }, description: 'Worksheet names to delete.' },
            renameSheets: {
              type: 'array', description: 'Rename worksheets and update formula references.',
              items: {
                type: 'object', required: ['from', 'to'],
                properties: { from: { type: 'string' }, to: { type: 'string' } },
              },
            },
            cells: {
              type: 'array',
              description: 'Cell updates: [{ sheet?, address: "B5", value?: 100, formula?: "=SUM(B2:B4)", style?: { bold?, italic?, color?, fill?, numFmt?, align? } }]',
              items: {
                type: 'object',
                properties: {
                  sheet: { type: 'string' },
                  address: { type: 'string' },
                  value: {},
                  formula: { type: 'string' },
                  result: { description: 'Optional cached formula result.' },
                  style: { type: 'object' },
                },
                required: ['address'],
              },
            },
            table: {
              type: 'object',
              description: 'Write a 2D table block: { sheet?, startCell?: "A1", headers?: string[], rows: any[][] }',
              properties: {
                sheet: { type: 'string' },
                startCell: { type: 'string' },
                headers: { type: 'array', items: { type: 'string' } },
                rows: { type: 'array', items: { type: 'array' } },
              },
            },
            merges: { type: 'array', items: { type: 'string' }, description: 'A1 ranges to merge, e.g. ["A1:E1"].' },
            columnWidths: { type: 'object', description: 'Column widths map, e.g. { "A": 24, "B": 15 }.' },
            rowHeights: {
              type: 'object', additionalProperties: { type: 'number' },
              description: 'Map of 1-based row numbers to heights in points, e.g. { "2": 24 }.',
            },
            clearRanges: {
              type: 'array', items: { type: 'string' },
              description: 'A1 ranges to clear before writing cells. May include sheet names. Cell formatting stays in place.',
            },
            freezePane: {
              type: 'object',
              description: 'Freeze the first row and column counts on a sheet. Use zero for both to unfreeze.',
              properties: {
                sheet: { type: 'string' }, row: { type: 'integer', minimum: 0 }, column: { type: 'integer', minimum: 0 },
              },
            },
            autoFilter: {
              description: 'Set an A1 filter range or clear the filter with null or { sheet, range: null }.',
              anyOf: [
                { type: 'string' }, { type: 'null' },
                { type: 'object', properties: { sheet: { type: 'string' }, range: { type: ['string', 'null'] } } },
              ],
            },
            summary: { type: 'string', description: 'Short summary for the Studio Diff Ledger.' },
          },
          required: ['filePath'],
        },
      },
      {
        name: 'studio_read_docx',
        title: 'Read Word Document (.docx)',
        description: 'Read a Word .docx document structure: heading outline, paragraph/table block IDs, headers/footers, and formatted preview.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute path to .docx file.' },
          },
          required: ['filePath'],
        },
      },
      {
        name: 'studio_edit_docx',
        title: 'Create or Surgically Edit Word Document (.docx)',
        description:
          'Edit Word blocks or heading sections, replace text across paragraphs and tables, and update headers or footers. Surgical edits preserve untouched OpenXML parts and page setup.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute path to .docx file.' },
            baseRevision: { type: 'string', description: 'Optional revision token from studio_read_docx.' },
            createIfMissing: { type: 'boolean', description: 'Create .docx if missing.' },
            headerText: { type: 'string', description: 'Set header text on a new or existing document. Omit to preserve it.' },
            footerText: { type: 'string', description: 'Set footer text on a new or existing document. Omit to preserve it.' },
            targetHeading: { type: 'string', description: 'Default heading title for replaceSection and insertAfterHeading operations.' },
            findReplace: {
              description: 'One or more literal replacements after the listed operations. May also be used as an action within operations.',
              anyOf: [
                { type: 'object', properties: WORD_FIND_REPLACE_PROPERTIES, required: ['find'] },
                { type: 'array', items: { type: 'object', properties: WORD_FIND_REPLACE_PROPERTIES, required: ['find'] } },
              ],
            },
            operations: {
              type: 'array',
              description: 'Use replace, insertAfter, insertBefore, delete, or append for blocks. Use replaceSection or insertAfterHeading to target a heading, or findReplace for literal text replacement.',
              items: {
                type: 'object',
                properties: {
                  action: { type: 'string' },
                  targetId: { type: 'string', description: 'Block ID from studio_read_docx.' },
                  targetHeading: { type: 'string', description: 'Heading text for replaceSection or insertAfterHeading.' },
                  blocks: { type: 'array', items: { type: 'object' }, description: 'Replacement or inserted blocks. Can also specify one block in the operation.' },
                  kind: { type: 'string', description: 'paragraph, table, image, or pageBreak.' },
                  headingLevel: { description: 'Heading level 1–6.' },
                  text: { description: 'Paragraph text.' },
                  rows: { type: 'array', items: { type: 'array' }, description: 'Table rows.' },
                  ...WORD_FIND_REPLACE_PROPERTIES,
                },
              },
            },
            replaceAllBlocks: {
              type: 'array',
              description: 'Optional full list of blocks when generating or rewriting an entire document.',
              items: { type: 'object' },
            },
            summary: { type: 'string', description: 'Short summary for the Studio Diff Ledger.' },
          },
          required: ['filePath'],
        },
      },
      {
        name: 'studio_read_pptx',
        title: 'Read PowerPoint Presentation (.pptx)',
        description: 'Read slide deck layout, slide count, element IDs/positions/text/tables, and speaker notes from a .pptx file.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute path to .pptx file.' },
          },
          required: ['filePath'],
        },
      },
      {
        name: 'studio_edit_pptx',
        title: 'Create or Edit PowerPoint Presentation (.pptx)',
        description:
          'Generate or edit PowerPoint decks with rich text, tables, shapes, connectors, images, and notes. Add, duplicate, delete, or reorder slides and refresh Slide Canvas.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute path to .pptx file.' },
            baseRevision: { type: 'string', description: 'Optional revision token from studio_read_pptx.' },
            createIfMissing: { type: 'boolean', description: 'Create .pptx if missing.' },
            layout: { type: 'string', enum: ['16:9', '4:3'], description: 'Presentation aspect ratio (default 16:9).' },
            replaceAllSlides: {
              type: 'array',
              description: 'Full list of slide specs with template, background, title, subtitle, bullets, table, notes, and optional custom elements.',
              items: { type: 'object', properties: { elements: { type: 'array', items: SLIDE_ELEMENT_SCHEMA } } },
            },
            addSlides: {
              type: 'array',
              description: 'Slides to append or insert (`insertAt`: 1-based slide position).',
              items: { type: 'object', properties: { elements: { type: 'array', items: SLIDE_ELEMENT_SCHEMA } } },
            },
            updateSlides: {
              type: 'array',
              description: 'Patch a 1-based slide using background, notes, elements, or patchElements keyed by element ID.',
              items: {
                type: 'object',
                properties: {
                  slideIndex: { description: '1-based slide index.' },
                  elements: { type: 'array', items: SLIDE_ELEMENT_SCHEMA },
                  patchElements: { type: 'array', items: SLIDE_ELEMENT_SCHEMA },
                },
              },
            },
            duplicateSlideIndices: {
              type: 'array', items: { type: 'integer', minimum: 1 },
              description: '1-based source slide positions before insertions and deletions. Copies follow their source and retain its elements and notes.',
            },
            deleteSlideIndices: {
              type: 'array',
              items: { type: 'integer' },
              description: '1-based slide indices to remove.',
            },
            reorderSlides: {
              type: 'array',
              items: { type: 'integer' },
              description: 'New permutation of 1-based slide indices.',
            },
            summary: { type: 'string', description: 'Short summary for the Studio Diff Ledger.' },
          },
          required: ['filePath'],
        },
      },
      {
        name: 'studio_video_clip',
        title: 'Capture Video Frame or Multimodal Clip (FFmpeg)',
        description:
          'Extract a high-res PNG frame (`mode: "frame"`) or an H.264/AAC MP4 segment (`mode: "clip"`) from a local video via FFmpeg so AI can inspect it with `read_file` or insert it into Markdown.',
        inputSchema: {
          type: 'object',
          properties: {
            videoPath: { type: 'string', description: 'Absolute path to the video file.' },
            mode: { type: 'string', enum: ['frame', 'clip'], description: '"frame" for PNG still, "clip" for MP4 video segment.' },
            startSeconds: { type: 'number', description: 'Timestamp in seconds (frame time or clip start).' },
            endSeconds: { type: 'number', description: 'Clip end timestamp in seconds (for mode="clip").' },
            targetMarkdownPath: { type: 'string', description: 'Optional Markdown path so captured frame lands in its `assets/` folder.' },
          },
          required: ['videoPath'],
        },
      },
      {
        name: 'studio_convert_document',
        title: 'Convert Markdown, Word, or Excel',
        description: 'Convert Markdown to Word, Word to Markdown with extracted images, or an Excel/CSV/TSV selection to Markdown tables.',
        inputSchema: {
          type: 'object',
          properties: {
            direction: { type: 'string', enum: ['md-to-docx', 'docx-to-md', 'xlsx-to-md'] },
            filePath: { type: 'string', description: 'Absolute source file path. May be omitted for inline markdownText.' },
            markdownPath: { type: 'string', description: 'Source path alias for md-to-docx.' },
            docxPath: { type: 'string', description: 'Source path alias for docx-to-md.' },
            markdownText: { type: 'string', description: 'Optional Markdown source for md-to-docx. Takes precedence over file content.' },
            outputPath: { type: 'string', description: 'Absolute destination. Required for md-to-docx, optional when returning Markdown.' },
            title: { type: 'string', description: 'Title for md-to-docx.' },
            headerText: { type: 'string', description: 'Header text for md-to-docx.' },
            footerText: { type: 'string', description: 'Footer text for md-to-docx.' },
            includeHtml: { type: 'boolean', description: 'Include a Mammoth HTML preview for docx-to-md.' },
            sheet: {
              anyOf: [{ type: 'string' }, { type: 'integer', minimum: 1 }],
              description: 'Worksheet name, ID, or 1-based position for xlsx-to-md.',
            },
            range: { type: 'string', description: 'Optional A1 selection for xlsx-to-md.' },
          },
          required: ['direction'],
        },
      },
      {
        name: 'studio_annotations',
        title: 'Manage Bookmarks, Review Comments, and Timestamp Pins',
        description: 'List, upsert, or delete annotations in the persistent Studio ledger. File anchors can reference lines, cell ranges, Word blocks, slides, or media timestamps.',
        inputSchema: {
          type: 'object',
          properties: {
            action: { type: 'string', enum: ['list', 'upsert', 'delete'] },
            filePath: { type: 'string', description: 'Absolute file path for list or upsert. Required for a new annotation.' },
            workspaceRoot: { type: 'string', description: 'Optional directory filter for list. Defaults to the active workspace when no filePath is given.' },
            id: { type: 'string', description: 'ID for delete or updating an existing annotation. Omit to generate one.' },
            fileKind: { type: 'string', description: 'File category, normally inferred from the path.' },
            kind: { type: 'string', description: 'Annotation kind such as bookmark, comment, or pin. Defaults to bookmark.' },
            anchor: {
              type: 'object',
              description: 'Location data, e.g. { line: 3 }, { sheet: "Summary", range: "B2" }, { blockId: "p-2" }, { slideIndex: 2 }, or { timeSeconds: 12.5 }.',
            },
            content: { type: 'string', description: 'Annotation text.' },
            color: { type: ['string', 'null'], description: 'Optional color. Set null to clear it.' },
            author: { type: 'string' },
            resolved: { type: 'boolean' },
          },
          required: ['action'],
        },
      },
      {
        name: 'studio_media_inspect',
        title: 'Inspect Video or Audio',
        description: 'Probe local media codecs, dimensions, duration, and frame rate, read sidecar SRT/VTT cues, and optionally compute a cached audio waveform.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute path to a video or audio file.' },
            includeWaveform: { type: 'boolean', description: 'Include peak and RMS amplitude buckets (default false).' },
            buckets: { type: 'integer', minimum: 1, maximum: 10000, description: 'Number of waveform buckets (default 240).' },
            maxCues: { type: 'integer', minimum: 0, description: 'Maximum subtitle cues per sidecar (default 100). Zero returns track metadata only.' },
          },
          required: ['filePath'],
        },
      },
      {
        name: 'studio_app_status',
        title: 'Studio App Internal Status',
        description: 'App-only bootstrap & recent Diff query.',
        inputSchema: {
          type: 'object',
          properties: {
            workspaceRoot: { type: 'string' },
          },
        },
        _meta: APP_ONLY_META,
      },
      {
        name: 'studio_app_rollback',
        title: 'Studio App Rollback Diff',
        description: 'App-only 1-click Diff rollback.',
        inputSchema: {
          type: 'object',
          properties: {
            diffId: { type: 'string' },
          },
          required: ['diffId'],
        },
        _meta: APP_ONLY_META,
      },
      {
        name: 'studio_app_redo',
        title: 'Studio App Redo Diff',
        description: 'App-only 1-click redo of a rolled-back Diff entry, guarded by the current document revision.',
        inputSchema: {
          type: 'object',
          properties: { diffId: { type: 'string' } },
          required: ['diffId'],
        },
        _meta: APP_ONLY_META,
      },
    ],
  }));

  const callTool = async (req) => {
    const { name, arguments: rawArgs } = req.params;
    const args = rawArgs && typeof rawArgs === 'object' ? rawArgs : {};

    try {
      if (name === 'studio_open') {
        const wsRoot = args.workspaceRoot ? canonicalizePath(args.workspaceRoot) : daemon.defaultWorkspace;
        let targetFile = args.filePath ? canonicalizePath(args.filePath) : null;
        let category = targetFile ? detectFileCategory(targetFile) : null;

        if (targetFile && fs.existsSync(targetFile)) {
          daemon.watchFile(targetFile);
          hub.recordRecentFile(targetFile, wsRoot, {
            line: args.line,
            sheet: args.sheet,
            range: args.range,
            slideIndex: args.slideIndex,
            timeSeconds: args.timeSeconds,
          });
          hub.broadcast({
            type: 'open-file',
            filePath: targetFile,
            category,
            workspaceRoot: wsRoot,
            line: args.line ?? null,
            sheet: args.sheet ?? null,
            range: args.range ?? null,
            slideIndex: args.slideIndex ?? null,
            timeSeconds: args.timeSeconds ?? null,
          });
        }

        const structured = {
          daemonOrigin: daemon.origin,
          baseUrl: daemon.baseUrl,
          wsUrl: daemon.wsUrl,
          workbenchUrl: daemon.workbenchUrl({
            workspace: wsRoot,
            ...(targetFile ? { file: targetFile } : {}),
            ...(args.line ? { line: args.line } : {}),
            ...(args.sheet ? { sheet: args.sheet } : {}),
            ...(args.range ? { range: args.range } : {}),
            ...(args.slideIndex ? { slide: args.slideIndex } : {}),
            ...(args.timeSeconds !== undefined ? { t: args.timeSeconds } : {}),
          }),
          workspaceRoot: wsRoot,
          filePath: targetFile,
          category,
          jump: {
            line: args.line ?? null,
            sheet: args.sheet ?? null,
            range: args.range ?? null,
            slideIndex: args.slideIndex ?? null,
            timeSeconds: args.timeSeconds ?? null,
          },
        };

        const msg = targetFile
          ? `Opened ${path.basename(targetFile)} (${category}) in MarkPilot Studio.`
          : `Opened MarkPilot Studio workbench at ${wsRoot}.`;

        return {
          content: [{ type: 'text', text: msg }],
          structuredContent: structured,
        };
      }

      if (name === 'studio_inspect_workspace') {
        const wsRoot = args.workspaceRoot ? canonicalizePath(args.workspaceRoot) : daemon.defaultWorkspace;
        const scan = await scanWorkspaceFiles(wsRoot, 200);
        const byCat = { markdown: 0, xlsx: 0, docx: 0, pptx: 0, media: 0, code: 0 };
        for (const f of scan.files) byCat[f.category] = (byCat[f.category] || 0) + 1;
        const recentDiffs = hub.listDiffs(null, 10);

        const summaryLines = [
          `Workspace: ${scan.workspaceRoot}`,
          `Total files indexed: ${scan.files.length} (Markdown: ${byCat.markdown}, Excel: ${byCat.xlsx}, Word: ${byCat.docx}, PPT: ${byCat.pptx}, Media: ${byCat.media}, Code/Text: ${byCat.code})`,
          '',
          'Files:',
          ...scan.files.slice(0, 80).map((f) => `- [${f.category}] ${f.relativePath} (${f.bytes} B)`),
        ];
        if (recentDiffs.length > 0) {
          summaryLines.push('', 'Recent Co-Editing Diffs:');
          for (const d of recentDiffs) {
            summaryLines.push(`- ${d.id.slice(0, 8)} | ${d.fileName} | ${d.actor} | ${d.summary}${d.undoneAt ? ' (ROLLED BACK)' : ''}`);
          }
        }
        return {
          content: [{ type: 'text', text: summaryLines.join('\n') }],
        };
      }

      if (name === 'studio_search_workspace') {
        const workspaceRoot = requirePath(args.workspaceRoot ?? daemon.defaultWorkspace, 'workspaceRoot');
        const maxResults = args.maxResults ?? 100;
        if (!Number.isSafeInteger(maxResults) || maxResults < 0 || maxResults > 500) {
          throw studioError('STUDIO_BAD_REQUEST', 'maxResults must be an integer from 0 to 500.');
        }
        const hits = await searchWorkspaceContent(workspaceRoot, {
          query: args.query, categories: args.categories,
          caseSensitive: args.caseSensitive === true, regex: args.regex === true, maxResults,
        });
        return {
          content: [{ type: 'text', text: `Found ${hits.length} workspace matches in ${workspaceRoot}.` }],
          structuredContent: { ok: true, workspaceRoot, hits },
        };
      }

      if (name === 'studio_read_markdown') {
        const state = await hub.readMarkdownState(args.filePath);
        const { frontmatter, headings, mathBlocks, mermaidBlocks } = extractMarkdownStructure(state.text);
        const span = (start, end) => `L${start}-L${end}`;
        const structure = {
          frontmatter,
          headings: headings.map((h) => ({ ...h, span: span(h.line, h.endLine) })),
          mathBlockCount: mathBlocks.length,
          mermaidBlockCount: mermaidBlocks.length,
        };
        const win = formatNumberedLines(state.text, args.fromLine ?? 1, args.toLine ?? 250);
        const header = [
          `File: ${state.filePath}`,
          `Authority: ${state.authority}${state.dirty ? ' (has unsaved live edits)' : ''}`,
          `Revision: ${state.revision}`,
          `Lines: ${win.startLine}..${win.endLine} of ${win.totalLines}`,
          structure.headings.length
            ? `Outline: ${structure.headings.map((h) => `${'#'.repeat(h.level)} ${h.title} (${h.span})`).join(' | ')}`
            : 'Outline: (no headings)',
          `Structure: frontmatter ${frontmatter ? span(frontmatter.startLine, frontmatter.endLine) : '(none)'} | ${structure.mathBlockCount} math blocks | ${structure.mermaidBlockCount} Mermaid blocks`,
          '---',
          win.formatted,
        ].join('\n');
        return {
          content: [{ type: 'text', text: header }],
          structuredContent: {
            filePath: state.filePath, authority: state.authority, dirty: state.dirty, revision: state.revision, structure,
          },
        };
      }

      if (name === 'studio_edit_markdown') {
        const filePath = requirePath(args.filePath);
        if (args.createIfMissing) {
          const created = await hub.withFileLock(filePath, async () => {
            if (fs.existsSync(filePath)) return null;
            const baseRevision = 'rev1:disk:0:new';
            assertBaseRevision(filePath, args.baseRevision, baseRevision);
            // Creation with the original parameters uses the supplied initial text.
            const spec = args.edits === undefined && args.heading === undefined && args.replaceAll === undefined
              ? { newString: args.newString ?? args.appendString ?? '' }
              : args;
            const initial = applyMarkdownMutation('', spec);
            const written = await hub.writeTextDocument(filePath, initial, {
              kind: 'disk', expectedBytes: null, expectedRevision: baseRevision,
            });
            const diffId = recordEdit('markdown', {
              filePath, baseRevision, revision: written.revision,
              beforeBytes: Buffer.alloc(0), afterBytes: written.rawBytes, beforePreview: '', afterPreview: initial,
            }, args.summary || `Created ${path.basename(filePath)}`);
            return { ok: true, created: true, filePath, authority: 'disk', revision: written.revision, baseRevision, diffId };
          });
          if (created) {
            return {
              content: [{ type: 'text', text: `Created Markdown ${filePath}\nRevision: ${created.revision}\nDiff ID: ${created.diffId}` }],
              structuredContent: created,
            };
          }
        }

        const edited = await hub.applyMarkdownEdit({
          filePath,
          baseRevision: args.baseRevision,
          summary: args.summary || (args.fromLine ? `AI edited lines ${args.fromLine}–${args.toLine || args.fromLine}` : 'AI updated Markdown'),
          mutateText: (before) => {
            const next = applyMarkdownMutation(before, args);
            if (next !== before) daemon.suppressWatch(filePath);
            return next;
          },
        });
        daemon.watchFile(edited.filePath);

        return {
          content: [
            {
              type: 'text',
              text: edited.unchanged
                ? `No changes needed on ${edited.filePath} (Revision: ${edited.revision}).`
                : `Updated ${edited.filePath} (${edited.authority})\nNew Revision: ${edited.revision}\nDiff ID: ${edited.diffId} (${edited.linesBefore} -> ${edited.linesAfter} lines)`,
            },
          ],
          structuredContent: edited,
        };
      }

      if (name === 'studio_read_code') {
        const { filePath, text, revision } = await hub.readTextDocument(args.filePath);
        const win = formatNumberedLines(text, args.fromLine ?? 1, args.toLine ?? 250);
        return {
          content: [
            {
              type: 'text',
              text: `File: ${filePath}\nRevision: ${revision}\nLines: ${win.startLine}..${win.endLine} of ${win.totalLines}\n---\n${win.formatted}`,
            },
          ],
        };
      }

      if (name === 'studio_edit_code') {
        const filePath = requirePath(args.filePath);
        const edited = await hub.withFileLock(filePath, async () => {
          const before = await ifExists(() => hub.readTextDocument(filePath));
          if (!before && !args.createIfMissing) {
            throw studioError('STUDIO_FILE_NOT_FOUND', `File does not exist: ${filePath} (pass createIfMissing: true to create)`);
          }
          const baseRevision = before?.revision ?? 'rev1:code:0:new';
          assertBaseRevision(filePath, args.baseRevision, baseRevision);
          const afterText = before
            ? applyTextRangeMutation(before.text, args)
            : normalizeLf(args.newString ?? args.appendString ?? '');
          daemon.suppressWatch(filePath);
          const after = await hub.writeTextDocument(filePath, afterText, {
            expectedBytes: before?.rawBytes ?? null, expectedRevision: baseRevision,
          });
          const diffId = recordEdit('code', {
            filePath, baseRevision, revision: after.revision,
            beforeBytes: before?.rawBytes ?? Buffer.alloc(0), afterBytes: after.rawBytes,
            beforePreview: before?.text ?? '', afterPreview: after.text,
          }, args.summary || `AI edited ${path.basename(filePath)}`);
          return { filePath, revision: after.revision, diffId };
        });

        return {
          content: [
            {
              type: 'text',
              text: `Updated ${filePath}\nNew Revision: ${edited.revision}\nDiff ID: ${edited.diffId}`,
            },
          ],
        };
      }

      if (name === 'studio_read_xlsx') {
        const { sheet, range, maxRows } = args;
        const res = await readSpreadsheet(args.filePath, { sheet, range, maxRows });
        const sheetNames = res.univerData.sheetOrder.map((id) => res.univerData.sheets[id]?.name).filter(Boolean);
        return {
          content: [
            {
              type: 'text',
              text: `File: ${res.filePath}\nRevision: ${res.revision}\nSheets (${sheetNames.length}): ${sheetNames.join(', ')}\n\n${res.preview}`,
            },
          ],
        };
      }

      if (name === 'studio_edit_xlsx') {
        const res = await editOffice('xlsx', applyAiSpreadsheetEdits, args, 'AI updated spreadsheet');
        return {
          content: [
            {
              type: 'text',
              text: `Updated spreadsheet ${res.filePath}\nNew Revision: ${res.revision}\nDiff ID: ${res.diffId}\n\n${res.afterPreview}`,
            },
          ],
        };
      }

      if (name === 'studio_read_docx') {
        const res = await readDocx(args.filePath);
        return {
          content: [
            {
              type: 'text',
              text: `File: ${res.filePath}\nRevision: ${res.revision}\nBlocks: ${res.blocks.length}\nOutline: ${
                res.outline.map((o) => `[${o.id}] H${o.level} ${o.text}`).join(' | ') || '(none)'
              }\n\n${res.preview}`,
            },
          ],
        };
      }

      if (name === 'studio_edit_docx') {
        const res = await editOffice('docx', applyAiDocxEdits, args, 'AI updated Word document');
        return {
          content: [
            {
              type: 'text',
              text: `Updated Word document ${res.filePath}\nNew Revision: ${res.revision}\nDiff ID: ${res.diffId}\nTotal Blocks: ${res.blocks.length}`,
            },
          ],
        };
      }

      if (name === 'studio_read_pptx') {
        const res = await readPptx(args.filePath);
        return {
          content: [
            {
              type: 'text',
              text: `File: ${res.filePath}\nRevision: ${res.revision}\nSlides: ${res.deck.slides.length} (${res.deck.layout})\n\n${res.preview}`,
            },
          ],
        };
      }

      if (name === 'studio_edit_pptx') {
        const res = await editOffice('pptx', applyAiPptxEdits, args, 'AI updated presentation');
        return {
          content: [
            {
              type: 'text',
              text: `Updated PowerPoint ${res.filePath}\nNew Revision: ${res.revision}\nDiff ID: ${res.diffId}\nSlides: ${res.deck.slides.length}\n\n${res.afterPreview}`,
            },
          ],
        };
      }

      if (name === 'studio_video_clip') {
        const videoPath = canonicalizePath(args.videoPath);
        const mode = args.mode || (args.endSeconds !== undefined ? 'clip' : 'frame');
        if (mode === 'frame') {
          const frame = await captureVideoFrame({
            videoPath,
            timeSeconds: args.startSeconds ?? 0,
            targetMarkdownPath: args.targetMarkdownPath || '',
          });
          return {
            content: [
              {
                type: 'text',
                text: `Captured video frame at ${frame.timestampLabel}\nSaved to: ${frame.outputPath}\nMarkdown snippet: ${frame.markdownSnippet}\n(Use read_file on ${frame.outputPath} to inspect visually.)`,
              },
            ],
            structuredContent: frame,
          };
        } else {
          const clip = await clipVideoSegment({
            videoPath,
            startSeconds: args.startSeconds ?? 0,
            endSeconds: args.endSeconds ?? (Number(args.startSeconds || 0) + 15),
          });
          return {
            content: [
              {
                type: 'text',
                text: `Extracted multimodal video clip (${clip.rangeLabel}, ${clip.bytes} bytes)\nSaved to: ${clip.outputPath}\n(Use read_file on ${clip.outputPath} to watch and listen natively.)`,
              },
            ],
            structuredContent: clip,
          };
        }
      }

      if (name === 'studio_convert_document') {
        const { direction } = args;
        let result;
        switch (direction) {
          case 'md-to-docx': {
            const source = args.filePath ?? args.markdownPath;
            const markdownPath = source == null ? undefined : requirePath(source, 'markdownPath');
            const outputPath = requirePath(args.outputPath, 'outputPath');
            result = await hub.withFileLocks([outputPath, ...(markdownPath ? [markdownPath] : [])], async () => {
              const markdownText = args.markdownText ?? (markdownPath ? (await hub.readMarkdownState(markdownPath)).text : undefined);
              return convertMarkdownToDocx({ ...args, markdownPath, markdownText, outputPath });
            });
            break;
          }
          case 'docx-to-md': {
            const docxPath = requirePath(args.filePath ?? args.docxPath, 'docxPath');
            const outputPath = args.outputPath == null ? undefined : requirePath(args.outputPath, 'outputPath');
            result = await hub.withFileLocks([docxPath, ...(outputPath ? [outputPath] : [])],
              () => convertDocxToMarkdown({ ...args, docxPath, outputPath }));
            break;
          }
          case 'xlsx-to-md': {
            const filePath = requirePath(args.filePath);
            const outputPath = args.outputPath == null ? undefined : requirePath(args.outputPath, 'outputPath');
            if (filePath === outputPath) throw studioError('STUDIO_BAD_REQUEST', 'The Markdown output must differ from the spreadsheet source.');
            result = await hub.withFileLocks([filePath, ...(outputPath ? [outputPath] : [])], async () => {
              const converted = await convertSpreadsheetToMarkdown({ ...args, filePath });
              if (outputPath) await writeFileAtomic(outputPath, Buffer.from(converted.markdown, 'utf8'));
              return { ...converted, outputPath };
            });
            break;
          }
          default:
            throw studioError('STUDIO_BAD_REQUEST', 'direction must be md-to-docx, docx-to-md, or xlsx-to-md.');
        }
        return {
          content: [{ type: 'text', text: `Converted ${direction}${result.outputPath ? ` to ${result.outputPath}` : ''}.` }],
          structuredContent: { ok: true, direction, ...result },
        };
      }

      if (name === 'studio_annotations') {
        switch (args.action) {
          case 'list': {
            const filePath = args.filePath == null ? null : requirePath(args.filePath);
            const workspaceRoot = args.workspaceRoot == null
              ? (filePath ? null : daemon.defaultWorkspace)
              : requirePath(args.workspaceRoot, 'workspaceRoot');
            const annotations = hub.listAnnotations(filePath, workspaceRoot);
            return {
              content: [{ type: 'text', text: `Found ${annotations.length} annotations.` }],
              structuredContent: { ok: true, annotations },
            };
          }
          case 'upsert': {
            const annotation = hub.upsertAnnotation(args);
            return {
              content: [{ type: 'text', text: `Saved annotation ${annotation.id}.` }],
              structuredContent: { ok: true, annotation },
            };
          }
          case 'delete': {
            const annotation = hub.deleteAnnotation(args.id);
            return {
              content: [{ type: 'text', text: annotation ? `Deleted annotation ${annotation.id}.` : 'Annotation already absent.' }],
              structuredContent: { ok: true, deleted: annotation !== null, annotation },
            };
          }
          default:
            throw studioError('STUDIO_BAD_REQUEST', 'action must be list, upsert, or delete.');
        }
      }

      if (name === 'studio_media_inspect') {
        const filePath = requirePath(args.filePath);
        const maxCues = args.maxCues ?? 100;
        if (!Number.isSafeInteger(maxCues) || maxCues < 0) {
          throw studioError('STUDIO_BAD_REQUEST', 'maxCues must be a non-negative integer.');
        }
        const info = await probeMedia(filePath);
        const subtitles = [];
        for (const sidecar of await findSidecarSubtitles(filePath)) {
          const bytes = await ifExists(() => fsp.readFile(sidecar.filePath));
          if (!bytes) continue;
          const cues = await parseSubtitles(bytes);
          subtitles.push({
            name: sidecar.name, filePath: sidecar.filePath, format: path.extname(sidecar.name).slice(1).toLowerCase(),
            totalCues: cues.length, cues: cues.slice(0, maxCues),
          });
        }
        const waveform = args.includeWaveform === true
          ? await extractAudioWaveform(filePath, { buckets: args.buckets, cacheDir: path.join(hub.dataDir, 'media-cache') })
          : undefined;
        return {
          content: [{ type: 'text', text: `Inspected ${info.fileName} (${info.duration}s, ${subtitles.length} subtitle tracks).` }],
          structuredContent: { ok: true, ...info, subtitles, ...(waveform && { waveform }) },
        };
      }

      if (name === 'studio_app_status') {
        const wsRoot = args.workspaceRoot ? canonicalizePath(args.workspaceRoot) : daemon.defaultWorkspace;
        const diffs = hub.listDiffs(null, 20);
        const recent = hub.listRecentFiles(15);
        return {
          content: [{ type: 'text', text: 'ok' }],
          structuredContent: {
            ok: true,
            daemonOrigin: daemon.origin,
            baseUrl: daemon.baseUrl,
            wsUrl: daemon.wsUrl,
            workspaceRoot: wsRoot,
            diffs,
            recent,
          },
        };
      }

      if (name === 'studio_app_rollback') {
        const rolled = await hub.rollbackDiff(args.diffId);
        return {
          content: [{ type: 'text', text: `Rolled back ${rolled.rolledBackId}` }],
          structuredContent: rolled,
        };
      }

      if (name === 'studio_app_redo') {
        const redone = await hub.redoDiff(args.diffId);
        return {
          content: [{ type: 'text', text: `Redid ${redone.redoneId}` }],
          structuredContent: redone,
        };
      }

      throw studioError('STUDIO_BAD_REQUEST', `Unknown tool: ${name}`);
    } catch (err) {
      const error = String(err?.message || err);
      const code = err?.code || 'STUDIO_INTERNAL_ERROR';
      return {
        isError: true,
        content: [
          {
            type: 'text',
            text: `MarkPilot Studio Error (${name}): ${error}`,
          },
        ],
        structuredContent: {
          ok: false, error, code, status: TOOL_ERROR_STATUS[code] || 500,
          ...(err?.currentRevision !== undefined && { currentRevision: err.currentRevision }),
          ...(err?.expectedRevision !== undefined && { expectedRevision: err.expectedRevision }),
        },
      };
    }
  };

  server.setRequestHandler(CallToolRequestSchema, async (req) => limitToolResult(await callTool(req)));

  return { server, hub, daemon };
}

async function main() {
  const { server, hub, daemon } = await createStudioMcpServer();
  const transport = new StdioServerTransport();
  await server.connect(transport);

  const shutdown = async () => {
    await daemon.stop().catch(() => {});
    hub.close();
    process.exit(0);
  };
  process.on('SIGINT', shutdown);
  process.on('SIGTERM', shutdown);
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  main().catch((err) => {
    process.stderr.write(`[markpilot-studio] Fatal startup error: ${err?.stack || err}\n`);
    process.exit(1);
  });
}
