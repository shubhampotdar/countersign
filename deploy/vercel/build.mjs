// Builds the hosted demo in Vercel's prebuilt format (.vercel/output), then deploy it with:
//   node deploy/vercel/build.mjs && vercel deploy --prebuilt --prod
// What it makes:
//   static/                     the web app (vite build), served by Vercel's CDN
//   functions/api.func/         the whole API bundled into one file (deploy/vercel/entry.ts), with the demo data seeded
//                               here (seed-data/) and the sample files (examples/) beside it
//   config.json                 static files first, /api/* to the function, everything else to the web app
// Nothing in src/ is changed. The demo resets whenever the function goes cold (see deploy/vercel/entry.ts).
import { execFileSync } from 'node:child_process';
import { cpSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '..', '..');
const OUT = join(ROOT, '.vercel', 'output');
const FUNC = join(OUT, 'functions', 'api.func');
const bin = (n) => join(ROOT, 'node_modules', '.bin', n);
const run = (cmd, args, env = {}) =>
  execFileSync(cmd, args, { cwd: ROOT, stdio: 'inherit', env: { ...process.env, ...env } });

rmSync(OUT, { recursive: true, force: true });
mkdirSync(FUNC, { recursive: true });

// 1. demo data, seeded into a fresh folder (the local demo's data/ is left alone)
const seed = mkdtempSync(join(tmpdir(), 'countersign-seed-'));
run(bin('tsx'), ['scripts/seed.ts', '--force'], {
  COUNTERSIGN_DATA: seed,
  NODE_OPTIONS: '--disable-warning=ExperimentalWarning',
});
cpSync(seed, join(FUNC, 'seed-data'), {
  recursive: true,
  filter: (p) => !/\.db-(wal|shm)$/.test(p),
});
rmSync(seed, { recursive: true, force: true });

// 2. the web app
run(bin('vite'), ['build', '--logLevel', 'warn']);
cpSync(join(ROOT, 'dist', 'web'), join(OUT, 'static'), { recursive: true });

// 3. the API, one ESM file (CommonJS packages inside get a require())
run(bin('esbuild'), [
  'deploy/vercel/entry.ts',
  '--bundle',
  '--platform=node',
  '--target=node22',
  '--format=esm',
  `--outfile=${join(FUNC, 'index.mjs')}`,
  '--log-level=warning',
  '--banner:js=import { createRequire as __cr } from "node:module"; const require = __cr(import.meta.url);',
]);
cpSync(join(ROOT, 'examples'), join(FUNC, 'examples'), { recursive: true });
writeFileSync(
  join(FUNC, '.vc-config.json'),
  JSON.stringify(
    {
      runtime: 'nodejs22.x',
      handler: 'index.mjs',
      launcherType: 'Nodejs',
      shouldAddHelpers: false,
      maxDuration: 60,
      memory: 1024,
    },
    null,
    2,
  ),
);

writeFileSync(
  join(OUT, 'config.json'),
  JSON.stringify(
    {
      version: 3,
      routes: [
        {
          src: '/assets/(.*)',
          headers: { 'cache-control': 'public, max-age=31536000, immutable' },
          continue: true,
        },
        { handle: 'filesystem' },
        { src: '/api(/.*)?', dest: '/api' },
        { src: '/(.*)', dest: '/index.html' },
      ],
    },
    null,
    2,
  ),
);
console.log('Built', OUT);
