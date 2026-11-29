#!/usr/bin/env node
import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import * as esbuild from 'esbuild';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const STUDIO_ROOT = path.resolve(__dirname, '..');
const DIST_DIR = path.join(STUDIO_ROOT, 'web', 'dist');

async function main() {
  await fs.rm(DIST_DIR, { recursive: true, force: true });
  await fs.mkdir(DIST_DIR, { recursive: true });

  // 1. Bundle outer MCP App Shell (`mcp-shell.ts`) into a single self-contained HTML file
  //    for `ui://markpilot-studio/app.html` (strictly inline JS + CSS per Antigravity MCP Apps CSP!)
  const shellBuild = await esbuild.build({
    entryPoints: [path.join(STUDIO_ROOT, 'web', 'mcp-shell.ts')],
    bundle: true,
    write: false,
    format: 'iife',
    platform: 'browser',
    target: ['es2022'],
    minify: true,
  });
  const shellJs = shellBuild.outputFiles[0].text;
  const safeInlineJs = shellJs.replace(/<\/script>/gi, '<\\/script>');

  const mcpShellHtml = `<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>MarkPilot Studio</title>
  <style>
    html, body {
      margin: 0;
      padding: 0;
      width: 100%;
      height: 100%;
      overflow: hidden;
      background: var(--color-background-primary, #0f172a);
      color: var(--color-text-primary, #f1f5f9);
      font-family: var(--font-sans, system-ui, -apple-system, sans-serif);
    }
    #studio-frame {
      width: 100%;
      height: 100%;
      border: 0;
      display: block;
      background: transparent;
    }
    #boot-status {
      position: fixed;
      inset: 0;
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 13px;
      opacity: 0.72;
      pointer-events: none;
    }
  </style>
  <!--__STUDIO_BOOTSTRAP__-->
</head>
<body>
  <div id="boot-status">正在启动 MarkPilot Studio 工作台…</div>
  <iframe id="studio-frame" allow="clipboard-read; clipboard-write; fullscreen"></iframe>
  <script>${safeInlineJs}</script>
</body>
</html>`;

  await fs.writeFile(path.join(DIST_DIR, 'mcp-shell.html'), mcpShellHtml, 'utf8');

  // 2. Bundle full Studio Workbench (CM6 + Univer + Canvas-Editor + Slide Studio + Video Pro)
  await esbuild.build({
    entryPoints: [path.join(STUDIO_ROOT, 'web', 'workbench', 'app.ts')],
    bundle: true,
    outdir: DIST_DIR,
    entryNames: 'app',
    format: 'esm',
    platform: 'browser',
    target: ['es2022'],
    minify: true,
    sourcemap: false,
    loader: {
      '.woff': 'dataurl',
      '.woff2': 'dataurl',
      '.ttf': 'dataurl',
      '.svg': 'dataurl',
      '.png': 'dataurl',
    },
  });

  await fs.copyFile(
    path.join(STUDIO_ROOT, 'web', 'workbench', 'index.html'),
    path.join(DIST_DIR, 'index.html')
  );

  const shellStat = await fs.stat(path.join(DIST_DIR, 'mcp-shell.html'));
  const appJsStat = await fs.stat(path.join(DIST_DIR, 'app.js'));
  const appCssStat = await fs.stat(path.join(DIST_DIR, 'app.css'));

  console.log(
    `[build] OK — mcp-shell.html: ${(shellStat.size / 1024).toFixed(1)} KB | app.js: ${(appJsStat.size / 1048576).toFixed(2)} MB | app.css: ${(appCssStat.size / 1024).toFixed(1)} KB`
  );
}

main().catch((err) => {
  console.error('[build] FAILED:', err);
  process.exit(1);
});
