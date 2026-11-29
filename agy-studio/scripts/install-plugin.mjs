#!/usr/bin/env node
/**
 * Installs / updates MarkPilot Studio into Google Antigravity's global plugins directory:
 *   ~/.gemini/config/plugins/markpilot-studio
 *
 * - Copies plugin manifests, rules, skills, server, and built web/dist bundle.
 * - Links (junction on Windows, symlink on macOS/Linux, fallback copy) `node_modules` and `vendor`
 *   for instant updates and zero disk bloat.
 * - Writes `mcp_config.json` pinned to `process.execPath` with `--no-warnings` so Antigravity's
 *   Language Server can always launch Node v22+ even when GUI PATH omits custom Node directories.
 * - Never touches `~/.gemini/config/config.json`.
 */
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const STUDIO_ROOT = path.resolve(__dirname, '..');
const TARGET_PLUGIN_DIR = path.resolve(
  process.env.AGY_PLUGIN_TARGET || path.join(os.homedir(), '.gemini', 'config', 'plugins', 'markpilot-studio')
);

async function copyRecursive(src, dest) {
  const stat = await fsp.stat(src);
  if (stat.isDirectory()) {
    await fsp.mkdir(dest, { recursive: true });
    const entries = await fsp.readdir(src, { withFileTypes: true });
    for (const entry of entries) {
      if (entry.name.startsWith('._') || entry.name === '.DS_Store') continue;
      await copyRecursive(path.join(src, entry.name), path.join(dest, entry.name));
    }
  } else {
    await fsp.mkdir(path.dirname(dest), { recursive: true });
    await fsp.copyFile(src, dest);
  }
}

async function linkOrCopyDir(srcDir, destDir) {
  await fsp.rm(destDir, { recursive: true, force: true }).catch(() => {});
  await fsp.mkdir(path.dirname(destDir), { recursive: true });
  const linkType = process.platform === 'win32' ? 'junction' : 'dir';
  try {
    await fsp.symlink(srcDir, destDir, linkType);
    return 'linked';
  } catch {
    await copyRecursive(srcDir, destDir);
    return 'copied';
  }
}

async function main() {
  const requiredDist = path.join(STUDIO_ROOT, 'web', 'dist', 'mcp-shell.html');
  const requiredVendor = path.join(STUDIO_ROOT, 'vendor', 'markpilot', 'core.json');
  if (!fs.existsSync(requiredDist)) {
    throw new Error(`Missing built UI at ${requiredDist}. Run "npm run build" first.`);
  }
  if (!fs.existsSync(requiredVendor)) {
    throw new Error(`Missing synced MarkPilot core at ${requiredVendor}. Run "npm run sync:core" first.`);
  }

  console.log(`[install:agy] Installing MarkPilot Studio -> ${TARGET_PLUGIN_DIR}`);
  await fsp.rm(TARGET_PLUGIN_DIR, { recursive: true, force: true }).catch(() => {});
  await fsp.mkdir(TARGET_PLUGIN_DIR, { recursive: true });

  const copyItems = [
    'plugin.json',
    'package.json',
    'README.md',
    'assets',
    'rules',
    'skills',
    'server',
    'web/dist',
  ];

  for (const rel of copyItems) {
    const src = path.join(STUDIO_ROOT, rel);
    if (fs.existsSync(src)) {
      await copyRecursive(src, path.join(TARGET_PLUGIN_DIR, rel));
    }
  }

  const nmMode = await linkOrCopyDir(
    path.join(STUDIO_ROOT, 'node_modules'),
    path.join(TARGET_PLUGIN_DIR, 'node_modules')
  );
  const vendorMode = await linkOrCopyDir(
    path.join(STUDIO_ROOT, 'vendor', 'markpilot'),
    path.join(TARGET_PLUGIN_DIR, 'vendor', 'markpilot')
  );

  const installedMcpConfig = {
    mcpServers: {
      studio: {
        command: process.execPath,
        args: [
          '--no-warnings',
          '${PLUGIN_ROOT}/server/mcp-server.mjs',
          '--plugin-root=${PLUGIN_ROOT}',
          '--data-dir=${PLUGIN_DATA}',
        ],
      },
    },
  };

  await fsp.writeFile(
    path.join(TARGET_PLUGIN_DIR, 'mcp_config.json'),
    JSON.stringify(installedMcpConfig, null, 2) + '\n',
    'utf8'
  );

  console.log(
    `[install:agy] OK — Installed to ${TARGET_PLUGIN_DIR} (node=${process.execPath}, node_modules=${nmMode}, vendor=${vendorMode})`
  );
}

main().catch((err) => {
  console.error('[install:agy] FAILED:', err);
  process.exit(1);
});
