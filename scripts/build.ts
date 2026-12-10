/**
 * The production build (D25), into dist/:
 *   dist/web/                    the web app (vite)
 *   dist/server/countersign.js   the server and command line: `node dist/server/countersign.js serve`
 *   dist/server/worker.js        the engine's worker, found beside it (src/server/work/pool.ts)
 *   dist/server/*-[hash].js      code they share, and the server, loaded when a command needs it
 * Everything is bundled, packages too, except the worker pool (piscina), which finds its own
 * files at run time: it alone must be in node_modules (`npm ci --omit=dev` installs it).
 *   npm run build
 */
import { execFileSync } from 'node:child_process';
import { rmSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const out = path.join(root, 'dist', 'server');

execFileSync(path.join(root, 'node_modules', '.bin', 'vite'), ['build', '--logLevel', 'warn'], {
  cwd: root,
  stdio: 'inherit',
});

rmSync(out, { recursive: true, force: true });
await build({
  absWorkingDir: root,
  entryPoints: {
    countersign: 'src/cli/bin.ts',
    worker: 'src/server/work/worker.ts',
  },
  outdir: out,
  bundle: true,
  platform: 'node',
  target: 'node22',
  format: 'esm',
  // the server is a chunk of its own, loaded only for an operator command, so `diff` from a Git
  // driver never loads node:sqlite (nor warns that it is experimental); chunks sit beside the
  // entry points, so the pool still finds worker.js beside its own module
  splitting: true,
  chunkNames: '[name]-[hash]',
  external: ['piscina'],
  sourcemap: true,
  logLevel: 'warning',
  // the CommonJS packages inside call require()
  banner: {
    js: '#!/usr/bin/env node\nimport { createRequire as __createRequire } from "node:module"; const require = __createRequire(import.meta.url);',
  },
});
console.log('Built dist/web and dist/server.');
