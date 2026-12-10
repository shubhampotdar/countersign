/**
 * This checkout as a real instance: build the web app, then `countersign serve` with the
 * settings in COUNTERSIGN_* variables (docs/configuration.md). A new data folder opens on the
 * page that makes the first administrator. Never demo mode: that is `npm run demo`.
 *   npm start
 *   npm start -- --no-build   (serve the existing build)
 */
import { spawnSync } from 'node:child_process';

if (process.env.COUNTERSIGN_DEMO === 'true') {
  console.error(
    'npm start runs a real instance, never the demo: unset COUNTERSIGN_DEMO, or run `npm run demo`.',
  );
  process.exit(2);
}

const env = {
  ...process.env,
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

if (!process.argv.includes('--no-build')) {
  console.log('Building the web app…');
  run('npx', ['vite', 'build', '--logLevel', 'warn']);
}
run('npx', ['tsx', 'src/cli/bin.ts', 'serve']);
