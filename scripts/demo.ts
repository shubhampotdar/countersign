/**
 * The demo in one command: seed the sample data (first run only), build the web app, and serve
 * it in demo mode (D9): no sign-in, a menu of sample people, at http://localhost:4300 on this
 * machine only, unless COUNTERSIGN_HOST says otherwise.
 *   npm run demo
 *   npm run demo -- --no-build   (serve the existing build)
 * Demo mode opens only a database the demo's seed made, so it can never serve real data.
 */
import { spawnSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import { loadConfig } from '../src/server/config';

const env = {
  ...process.env,
  COUNTERSIGN_DEMO: 'true',
  // --expose-gc: the engine collects between its costliest phases, in the workers too
  NODE_OPTIONS:
    `${process.env.NODE_OPTIONS ?? ''} --disable-warning=ExperimentalWarning --expose-gc`.trim(),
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

if (!existsSync(loadConfig(env).databaseFile)) {
  console.log('First run: creating the demo data…');
  run('npx', ['tsx', 'scripts/seed.ts']);
}
if (!process.argv.includes('--no-build')) {
  console.log('Building the web app…');
  run('npx', ['vite', 'build', '--logLevel', 'warn']);
}
run('npx', ['tsx', 'src/server/index.ts']);
