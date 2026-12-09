/**
 * One command for the demo: seed (first run only), build the web app, start the server.
 *   npm start            -> http://localhost:4300
 *   npm start -- --no-build   (serve the existing build)
 */
import { spawnSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import path from 'node:path';
import { DATA_DIR } from '../src/server/db';

const env = {
  ...process.env,
  NODE_OPTIONS: `${process.env.NODE_OPTIONS ?? ''} --disable-warning=ExperimentalWarning`.trim(),
};

/** Runs a command in the foreground and stops here if it fails. */
function run(command: string, args: string[]): void {
  // npx is a .cmd script on Windows, which only a shell can start
  const result = spawnSync(command, args, {
    stdio: 'inherit',
    env,
    shell: process.platform === 'win32',
  });
  if (result.status !== 0) process.exit(result.status ?? 1);
}

if (!existsSync(path.join(DATA_DIR, 'countersign.db'))) {
  console.log('First run: creating demo data…');
  run('npx', ['tsx', 'scripts/seed.ts']);
}
if (!process.argv.includes('--no-build')) {
  console.log('Building the web app…');
  run('npx', ['vite', 'build', '--logLevel', 'warn']);
}
run('npx', ['tsx', 'src/server/index.ts']);
