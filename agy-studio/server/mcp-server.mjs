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
  canonicalizePath,
  detectFileCategory,
  makeRevision,
  normalizeLf,
  writeFileAtomic,
} from './live-hub.mjs';
import { StudioDaemon, scanWorkspaceFiles } from './studio-daemon.mjs';
import { readSpreadsheet, applyAiSpreadsheetEdits } from './office-xlsx.mjs';
import { readDocx, applyAiDocxEdits } from './office-docx.mjs';
import { readPptx, applyAiPptxEdits } from './office-pptx.mjs';
import { probeMedia, captureVideoFrame, clipVideoSegment } from './media-tools.mjs';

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

function extractMarkdownOutline(text) {
  const lines = normalizeLf(text).split('\n');
  const headings = [];
  let inFence = false;
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (/^\s*(`{3,}|~{3,})/.test(line)) {
      inFence = !inFence;
      continue;
    }
    if (inFence) continue;
    const m = /^(#{1,6})\s+(.+?)\s*$/.exec(line);
    if (m) {
      headings.push({
        level: m[1].length,
        title: m[2],
        line: i + 1,
      });
    }
  }
  return headings;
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
      throw new Error('oldString was not found in the document. Re-read the file to get exact lines.');
    }
    return src.slice(0, idx) + normalizeLf(newString ?? '') + src.slice(idx + needle.length);
  }
  if (Number.isSafeInteger(fromLine) && fromLine >= 1) {
    const lines = src.split('\n');
    const end = Number.isSafeInteger(toLine) && toLine >= fromLine ? toLine : fromLine;
    if (fromLine > lines.length + 1) {
      throw new Error(`fromLine ${fromLine} exceeds document length (${lines.length} lines)`);
    }
    const replacement = normalizeLf(newString ?? '').split('\n');
    const clampedEnd = Math.min(lines.length, end);
    lines.splice(fromLine - 1, Math.max(0, clampedEnd - fromLine + 1), ...replacement);
    return lines.join('\n');
  }
  if (typeof newString === 'string') {
    return normalizeLf(newString);
  }
  throw new Error('Provide either (fromLine, toLine, newString), (oldString, newString), or appendString.');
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
    const scriptTag = `<script>window.__STUDIO_BOOTSTRAP__ = ${JSON.stringify(bootstrap)};</script>`;
    return template.replace('<!--__STUDIO_BOOTSTRAP__-->', scriptTag);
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
        name: 'studio_read_markdown',
        title: 'Read Markdown Document (Live Room Aware)',
        description: 'Read a Markdown file from the active MarkPilot collaborative room (including unsaved live edits) or disk, returning its revision token, heading outline, and numbered lines.',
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
          'Apply a version-guarded edit to a Markdown document. Updates MarkPilot CM6 live in-place without losing user cursor/undo history, and logs an undoable entry in the Studio Diff Ledger.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute path to the .md file.' },
            baseRevision: { type: 'string', description: 'Optional revision token from studio_read_markdown for optimistic concurrency.' },
            createIfMissing: { type: 'boolean', description: 'Create the .md file if it does not exist yet.' },
            fromLine: { type: 'integer', description: '1-based start line to replace (inclusive).' },
            toLine: { type: 'integer', description: '1-based end line to replace (inclusive).' },
            oldString: { type: 'string', description: 'Alternative exact substring to replace.' },
            newString: { type: 'string', description: 'Replacement Markdown/LaTeX content.' },
            appendString: { type: 'string', description: 'Alternative Markdown content to append at the end of the file.' },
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
        description: 'Read worksheet names, cell values, formulas, and Markdown table preview from an .xlsx, .csv, or .tsv spreadsheet.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute path to .xlsx, .csv, or .tsv file.' },
          },
          required: ['filePath'],
        },
      },
      {
        name: 'studio_edit_xlsx',
        title: 'Create or Edit Excel Spreadsheet (.xlsx / .csv)',
        description:
          'Write cell values, Excel formulas (e.g. "=SUM(B2:B10)"), styles (bold, fill, color, numFmt), 2D tables, sheets, and column widths into an .xlsx/.csv file and live-refresh Univer in Studio.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute path to .xlsx or .csv file.' },
            baseRevision: { type: 'string', description: 'Optional revision token from studio_read_xlsx.' },
            createIfMissing: { type: 'boolean', description: 'Create a new .xlsx file if it does not exist.' },
            sheetName: { type: 'string', description: 'Default target worksheet name (e.g. "Sheet1").' },
            addSheets: { type: 'array', items: { type: 'string' }, description: 'Worksheet names to add.' },
            deleteSheets: { type: 'array', items: { type: 'string' }, description: 'Worksheet names to delete.' },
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
          'Create a new .docx or surgically replace/insert/delete/append paragraphs & tables by block ID while preserving original OpenXML page setup, headers, footers, and styles.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute path to .docx file.' },
            baseRevision: { type: 'string', description: 'Optional revision token from studio_read_docx.' },
            createIfMissing: { type: 'boolean', description: 'Create .docx if missing.' },
            headerText: { type: 'string', description: 'Optional header text (when creating new document).' },
            footerText: { type: 'string', description: 'Optional footer text (when creating new document).' },
            operations: {
              type: 'array',
              description: 'Surgical block operations: [{ action: "replace"|"insertAfter"|"insertBefore"|"delete"|"append", targetId?: "p-2", kind?: "paragraph"|"table", headingLevel?: 1..6, text?: "...", rows?: string[][] }]',
              items: { type: 'object' },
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
          'Generate a new .pptx presentation or edit slides in place (update slide text/shapes/tables/notes, add slides, delete slides, reorder slides) and live-refresh the interactive Slide Canvas.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string', description: 'Absolute path to .pptx file.' },
            baseRevision: { type: 'string', description: 'Optional revision token from studio_read_pptx.' },
            createIfMissing: { type: 'boolean', description: 'Create .pptx if missing.' },
            layout: { type: 'string', enum: ['16:9', '4:3'], description: 'Presentation aspect ratio (default 16:9).' },
            replaceAllSlides: {
              type: 'array',
              description: 'Full list of slide specs: [{ template?: "cover"|"content", background?: "#0F172A", title?: "...", subtitle?: "...", bullets?: string[], table?: string[][], notes?: "...", elements?: [...] }]',
              items: { type: 'object' },
            },
            addSlides: {
              type: 'array',
              description: 'Slides to append or insert (`insertAt`: 1-based slide position).',
              items: { type: 'object' },
            },
            updateSlides: {
              type: 'array',
              description: 'In-place slide updates: [{ slideIndex: 1, background?, notes?, patchElements?: [{ id: "el-1-2", text?, x?, y?, w?, h?, style? }], elements? }]',
              items: { type: 'object' },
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
    ],
  }));

  server.setRequestHandler(CallToolRequestSchema, async (req) => {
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

      if (name === 'studio_read_markdown') {
        const state = await hub.readMarkdownState(args.filePath);
        const outline = extractMarkdownOutline(state.text);
        const win = formatNumberedLines(state.text, args.fromLine ?? 1, args.toLine ?? 250);
        const header = [
          `File: ${state.filePath}`,
          `Authority: ${state.authority}${state.dirty ? ' (has unsaved live edits)' : ''}`,
          `Revision: ${state.revision}`,
          `Lines: ${win.startLine}..${win.endLine} of ${win.totalLines}`,
          outline.length
            ? `Outline: ${outline.map((h) => `${'#'.repeat(h.level)} ${h.title} (L${h.line})`).join(' | ')}`
            : 'Outline: (no headings)',
          '---',
          win.formatted,
        ].join('\n');
        return { content: [{ type: 'text', text: header }] };
      }

      if (name === 'studio_edit_markdown') {
        const canon = canonicalizePath(args.filePath);
        if (!fs.existsSync(canon)) {
          if (!args.createIfMissing) {
            throw new Error(`Markdown file does not exist: ${canon} (set createIfMissing: true to create it)`);
          }
          const initial = normalizeLf(args.newString ?? args.appendString ?? '');
          const outBytes = Buffer.from(initial, 'utf8');
          await writeFileAtomic(canon, outBytes);
          const rev = makeRevision('disk', initial);
          const diff = hub.recordDiff({
            filePath: canon,
            fileKind: 'markdown',
            actor: 'ai',
            summary: args.summary || `Created ${path.basename(canon)}`,
            baseRevision: 'rev1:disk:0:new',
            resultRevision: rev,
            beforeBytes: Buffer.alloc(0),
            afterBytes: outBytes,
            beforePreview: '',
            afterPreview: initial,
          });
          daemon.watchFile(canon);
          hub.broadcast({ type: 'file-updated', filePath: canon, fileKind: 'markdown', actor: 'ai', revision: rev, diffId: diff.id });
          return {
            content: [{ type: 'text', text: `Created Markdown ${canon}\nRevision: ${rev}\nDiff ID: ${diff.id}` }],
          };
        }

        const edited = await hub.applyMarkdownEdit({
          filePath: canon,
          baseRevision: args.baseRevision,
          summary: args.summary || (args.fromLine ? `AI edited lines ${args.fromLine}–${args.toLine || args.fromLine}` : 'AI updated Markdown'),
          mutateText: (before) => applyTextRangeMutation(before, args),
        });

        return {
          content: [
            {
              type: 'text',
              text: edited.unchanged
                ? `No changes needed on ${edited.filePath} (Revision: ${edited.revision}).`
                : `Updated ${edited.filePath} (${edited.authority})\nNew Revision: ${edited.revision}\nDiff ID: ${edited.diffId} (${edited.linesBefore} -> ${edited.linesAfter} lines)`,
            },
          ],
        };
      }

      if (name === 'studio_read_code') {
        const canon = canonicalizePath(args.filePath);
        const raw = await fsp.readFile(canon);
        const text = normalizeLf(hub.textCodec.decodeDocument(raw, canon).text);
        const rev = makeRevision('code', text);
        const win = formatNumberedLines(text, args.fromLine ?? 1, args.toLine ?? 250);
        return {
          content: [
            {
              type: 'text',
              text: `File: ${canon}\nRevision: ${rev}\nLines: ${win.startLine}..${win.endLine} of ${win.totalLines}\n---\n${win.formatted}`,
            },
          ],
        };
      }

      if (name === 'studio_edit_code') {
        const canon = canonicalizePath(args.filePath);
        let beforeText = '';
        let beforeRev = 'rev1:code:0:new';
        if (fs.existsSync(canon)) {
          const raw = await fsp.readFile(canon);
          beforeText = normalizeLf(hub.textCodec.decodeDocument(raw, canon).text);
          beforeRev = makeRevision('code', beforeText);
          if (args.baseRevision && args.baseRevision !== beforeRev) {
            throw new Error(`Revision conflict on ${path.basename(canon)}: expected ${args.baseRevision}, current is ${beforeRev}`);
          }
        } else if (!args.createIfMissing) {
          throw new Error(`File does not exist: ${canon} (pass createIfMissing: true to create)`);
        }

        const afterText = fs.existsSync(canon)
          ? applyTextRangeMutation(beforeText, args)
          : normalizeLf(args.newString ?? args.appendString ?? '');
        const afterBytes = Buffer.from(afterText, 'utf8');
        await writeFileAtomic(canon, afterBytes);
        const afterRev = makeRevision('code', afterText);

        const diff = hub.recordDiff({
          filePath: canon,
          fileKind: 'code',
          actor: 'ai',
          summary: args.summary || `AI edited ${path.basename(canon)}`,
          baseRevision: beforeRev,
          resultRevision: afterRev,
          beforeBytes: Buffer.from(beforeText, 'utf8'),
          afterBytes,
          beforePreview: beforeText,
          afterPreview: afterText,
        });
        daemon.watchFile(canon);
        hub.broadcast({
          type: 'file-updated',
          filePath: canon,
          fileKind: 'code',
          actor: 'ai',
          revision: afterRev,
          diffId: diff.id,
        });

        return {
          content: [
            {
              type: 'text',
              text: `Updated ${canon}\nNew Revision: ${afterRev}\nDiff ID: ${diff.id}`,
            },
          ],
        };
      }

      if (name === 'studio_read_xlsx') {
        const res = await readSpreadsheet(args.filePath);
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
        const res = await applyAiSpreadsheetEdits(args);
        const diff = hub.recordDiff({
          filePath: res.filePath,
          fileKind: 'xlsx',
          actor: 'ai',
          summary: args.summary || `AI updated spreadsheet ${path.basename(res.filePath)}`,
          baseRevision: res.baseRevision,
          resultRevision: res.revision,
          beforeBytes: res.beforeBytes,
          afterBytes: res.afterBytes,
          beforePreview: res.beforePreview,
          afterPreview: res.afterPreview,
        });
        daemon.watchFile(res.filePath);
        hub.broadcast({
          type: 'file-updated',
          filePath: res.filePath,
          fileKind: 'xlsx',
          actor: 'ai',
          revision: res.revision,
          diffId: diff.id,
        });
        return {
          content: [
            {
              type: 'text',
              text: `Updated spreadsheet ${res.filePath}\nNew Revision: ${res.revision}\nDiff ID: ${diff.id}\n\n${res.afterPreview}`,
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
        const res = await applyAiDocxEdits(args);
        const diff = hub.recordDiff({
          filePath: res.filePath,
          fileKind: 'docx',
          actor: 'ai',
          summary: args.summary || `AI updated Word document ${path.basename(res.filePath)}`,
          baseRevision: res.baseRevision,
          resultRevision: res.revision,
          beforeBytes: res.beforeBytes,
          afterBytes: res.afterBytes,
          beforePreview: res.beforePreview,
          afterPreview: res.afterPreview,
        });
        daemon.watchFile(res.filePath);
        hub.broadcast({
          type: 'file-updated',
          filePath: res.filePath,
          fileKind: 'docx',
          actor: 'ai',
          revision: res.revision,
          diffId: diff.id,
        });
        return {
          content: [
            {
              type: 'text',
              text: `Updated Word document ${res.filePath}\nNew Revision: ${res.revision}\nDiff ID: ${diff.id}\nTotal Blocks: ${res.blocks.length}`,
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
        const res = await applyAiPptxEdits(args);
        const diff = hub.recordDiff({
          filePath: res.filePath,
          fileKind: 'pptx',
          actor: 'ai',
          summary: args.summary || `AI updated presentation ${path.basename(res.filePath)}`,
          baseRevision: res.baseRevision,
          resultRevision: res.revision,
          beforeBytes: res.beforeBytes,
          afterBytes: res.afterBytes,
          beforePreview: res.beforePreview,
          afterPreview: res.afterPreview,
        });
        daemon.watchFile(res.filePath);
        hub.broadcast({
          type: 'file-updated',
          filePath: res.filePath,
          fileKind: 'pptx',
          actor: 'ai',
          revision: res.revision,
          diffId: diff.id,
        });
        return {
          content: [
            {
              type: 'text',
              text: `Updated PowerPoint ${res.filePath}\nNew Revision: ${res.revision}\nDiff ID: ${diff.id}\nSlides: ${res.deck.slides.length}\n\n${res.afterPreview}`,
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

      throw new Error(`Unknown tool: ${name}`);
    } catch (err) {
      return {
        isError: true,
        content: [
          {
            type: 'text',
            text: `MarkPilot Studio Error (${name}): ${String(err?.message || err)}`,
          },
        ],
      };
    }
  });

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
