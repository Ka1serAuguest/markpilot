import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const { status, error } = spawnSync(process.execPath, [
  '--no-warnings', '--test',
  'tests/wave1-core.test.mjs',
  'tests/wave2-office-media.test.mjs',
  'tests/wave3-mcp-e2e.test.mjs',
], { cwd: fileURLToPath(new URL('../', import.meta.url)), stdio: 'inherit' });

if (error) console.error(error);
process.exitCode = status ?? 1;
