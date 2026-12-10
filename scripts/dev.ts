/**
 * Development: the API server with reload (COUNTERSIGN_PORT, default 4300) and Vite with hot reload
 * (WEB_PORT, default 5173), which proxies /api to the server. The server runs the demo, seeded on
 * the first run, unless COUNTERSIGN_DEMO is set. To work on sign-in, give it a real data folder of
 * its own (docs/development.md, "With accounts"):
 *   COUNTERSIGN_DEMO=false COUNTERSIGN_DATA=data-real npm run dev
 */
import { spawn, spawnSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import { loadConfig } from '../src/server/config';

const env = {
  ...process.env,
  COUNTERSIGN_DEMO: process.env.COUNTERSIGN_DEMO ?? 'true',
  // --expose-gc: the engine collects between its costliest phases, in the workers too
  NODE_OPTIONS: '--disable-warning=ExperimentalWarning --expose-gc',
};

// demo mode opens only a database the demo's seed made
if (env.COUNTERSIGN_DEMO === 'true' && !existsSync(loadConfig(env).databaseFile)) {
  console.log('First run: creating the demo data…');
  const seeded = spawnSync('npx', ['tsx', 'scripts/seed.ts'], {
    stdio: 'inherit',
    env,
    shell: process.platform === 'win32',
  });
  if (seeded.status !== 0) process.exit(seeded.status ?? 1);
}
const children = [
  spawn('npx', ['tsx', 'watch', 'src/server/index.ts'], { stdio: 'inherit', env }),
  spawn('npx', ['vite'], { stdio: 'inherit', env }),
];

function stop(): void {
  for (const child of children) child.kill();
  process.exit(0);
}
process.on('SIGINT', stop);
process.on('SIGTERM', stop);
