#!/usr/bin/env node
/**
 * Syncs the untouched MarkPilot CM6 kernel, bridge scripts, host collaborative
 * SQLite store, and PDF exporter from ../dsh-markdown-editor-typora into
 * ./vendor/markpilot, and verifies every file in core.json byte-for-byte via SHA-256.
 *
 * Zero bytes of MarkPilot's CM6 kernel are ever modified.
 */
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const STUDIO_ROOT = path.resolve(__dirname, '..');
const UPSTREAM_DIR = path.resolve(STUDIO_ROOT, '..', 'dsh-markdown-editor-typora');
const TARGET_DIR = path.resolve(STUDIO_ROOT, 'vendor', 'markpilot');

function sha256File(filePath) {
  const buf = fs.readFileSync(filePath);
  return {
    bytes: buf.length,
    sha256: crypto.createHash('sha256').update(buf).digest('hex'),
  };
}

async function copyEntry(src, dest) {
  const stat = await fsp.stat(src);
  if (stat.isDirectory()) {
    await fsp.mkdir(dest, { recursive: true });
    const entries = await fsp.readdir(src, { withFileTypes: true });
    for (const entry of entries) {
      await copyEntry(path.join(src, entry.name), path.join(dest, entry.name));
    }
  } else {
    await fsp.mkdir(path.dirname(dest), { recursive: true });
    await fsp.copyFile(src, dest);
  }
}

export async function verifyCoreIntegrity(markpilotRoot) {
  const coreJsonPath = path.join(markpilotRoot, 'core.json');
  if (!fs.existsSync(coreJsonPath)) {
    throw new Error(`Missing core.json at ${coreJsonPath}`);
  }
  const coreManifest = JSON.parse(fs.readFileSync(coreJsonPath, 'utf8'));
  const cm6Root = path.join(markpilotRoot, 'renderer-cm6', 'cm6');
  let verifiedCount = 0;
  for (const item of coreManifest.files) {
    const abs = path.join(cm6Root, item.path);
    if (!fs.existsSync(abs)) {
      throw new Error(`Missing kernel file: ${item.path}`);
    }
    const actual = sha256File(abs);
    if (actual.bytes !== item.bytes || actual.sha256 !== item.sha256) {
      throw new Error(
        `Kernel integrity mismatch on ${item.path}: expected ${item.bytes}B/${item.sha256}, got ${actual.bytes}B/${actual.sha256}`
      );
    }
    verifiedCount++;
  }
  return {
    core: coreManifest.core,
    version: coreManifest.version,
    coreHash: coreManifest.coreHash,
    verifiedFiles: verifiedCount,
  };
}

async function main() {
  if (!fs.existsSync(UPSTREAM_DIR)) {
    if (fs.existsSync(path.join(TARGET_DIR, 'core.json'))) {
      const check = await verifyCoreIntegrity(TARGET_DIR);
      console.log('[sync:core] Using existing vendor/markpilot bundle:', JSON.stringify(check));
      return;
    }
    throw new Error(`Upstream directory not found: ${UPSTREAM_DIR}`);
  }

  console.log(`[sync:core] Syncing untouched MarkPilot assets from ${UPSTREAM_DIR} -> ${TARGET_DIR}`);
  await fsp.rm(TARGET_DIR, { recursive: true, force: true });
  await fsp.mkdir(TARGET_DIR, { recursive: true });

  const itemsToCopy = [
    'core.json',
    'host.json',
    'LICENSE',
    'THIRD-PARTY-NOTICES.md',
    'renderer-cm6',
    'host',
    'lib/pdf-export.cjs',
    'lib/documents-service.js',
    'lib/save-failure.js',
    'lib/vendor',
  ];

  for (const rel of itemsToCopy) {
    const src = path.join(UPSTREAM_DIR, rel);
    if (fs.existsSync(src)) {
      await copyEntry(src, path.join(TARGET_DIR, rel));
    }
  }

  const upstreamCheck = await verifyCoreIntegrity(UPSTREAM_DIR);
  const vendorCheck = await verifyCoreIntegrity(TARGET_DIR);
  console.log(
    `[sync:core] OK — ${vendorCheck.core} v${vendorCheck.version} (${vendorCheck.verifiedFiles} files SHA-256 verified, coreHash=${vendorCheck.coreHash.slice(0, 16)}…)`
  );
  if (upstreamCheck.coreHash !== vendorCheck.coreHash) {
    throw new Error('Core hash mismatch after sync!');
  }
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  main().catch((err) => {
    console.error('[sync:core] FAILED:', err);
    process.exit(1);
  });
}
