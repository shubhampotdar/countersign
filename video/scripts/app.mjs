/**
 * A private, frozen copy of the Countersign app to record against.
 *
 *   node scripts/app.mjs snapshot   copy the app (POC_DIR) into work/app and build its web front end
 *   node scripts/app.mjs seed       wipe work/data and seed the demo data into it
 *   node scripts/app.mjs start      start the copy on VIDEO_PORT (default 4320) and wait until it answers
 *   node scripts/app.mjs stop       stop it
 *
 * Why a copy: the app may be edited while a recording runs, and recording approves and merges change
 * requests, so it needs its own code and its own data. The copy shares the app's node_modules through a
 * symlink. Everything the recording creates lands in work/data.
 */
import { spawn, spawnSync } from 'node:child_process';
import {
  existsSync,
  mkdirSync,
  openSync,
  readFileSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { BASE, POC, PORT, VIDEO, WORK } from './lib/config.mjs';

export const APP = path.join(WORK, 'app');
export const DATA = path.join(WORK, 'data');
const PIDFILE = path.join(WORK, 'server.pid');
const SERVER_LOG = path.join(WORK, 'server.log');
/** Not needed to run the app, or large: dependencies, data, builds, screenshots, deploy output. */
const SNAPSHOT_EXCLUDES = [
  'node_modules',
  'data',
  'data.backup-*',
  'dist',
  'dist-e2e',
  'docs/screenshots',
  '.vercel',
];
const START_TIMEOUT_MS = 40_000;
const POLL_MS = 500;

const env = {
  ...process.env,
  PORT: String(PORT),
  COUNTERSIGN_DATA: DATA,
  NODE_OPTIONS: '--disable-warning=ExperimentalWarning', // node:sqlite warns on every start
};

function run(cmd, args, cwd = APP) {
  const r = spawnSync(cmd, args, { cwd, stdio: 'inherit', env });
  if (r.status !== 0) throw new Error(`${cmd} ${args.join(' ')} failed (${r.status ?? r.error})`);
}

export function snapshot() {
  mkdirSync(APP, { recursive: true });
  const excludes = SNAPSHOT_EXCLUDES.flatMap((p) => ['--exclude', p]);
  run('rsync', ['-a', '--delete', ...excludes, `${POC}/`, `${APP}/`], VIDEO);
  const nodeModules = path.join(APP, 'node_modules');
  if (!existsSync(nodeModules)) symlinkSync(path.join(POC, 'node_modules'), nodeModules);
  run('npx', ['vite', 'build', '--logLevel', 'warn']);
  writeFileSync(path.join(WORK, 'snapshot.txt'), `${new Date().toISOString()}\n`);
  console.log(`snapshot of ${path.relative(VIDEO, POC)} in ${path.relative(VIDEO, APP)}`);
}

export function seed() {
  stop();
  rmSync(DATA, { recursive: true, force: true });
  mkdirSync(DATA, { recursive: true });
  run('npx', ['tsx', 'scripts/seed.ts', '--force']);
}

const answers = async () => {
  try {
    return (await fetch(`${BASE}/api/bootstrap`)).ok;
  } catch {
    return false;
  }
};

export async function start() {
  if (await answers()) {
    console.log(`already running on ${BASE}`);
    return;
  }
  const log = openSync(SERVER_LOG, 'a');
  const child = spawn('npx', ['tsx', 'src/server/index.ts'], {
    cwd: APP,
    env,
    stdio: ['ignore', log, log],
    detached: true, // its own process group, so stop() can end npx and the server together
  });
  child.unref();
  writeFileSync(PIDFILE, String(child.pid));
  for (let waited = 0; waited < START_TIMEOUT_MS; waited += POLL_MS) {
    if (await answers()) {
      console.log(`server on ${BASE} (pid ${child.pid})`);
      return;
    }
    await new Promise((r) => setTimeout(r, POLL_MS));
  }
  throw new Error(`server did not start; see ${SERVER_LOG}`);
}

export function stop() {
  if (!existsSync(PIDFILE)) return;
  const pid = Number(readFileSync(PIDFILE, 'utf8'));
  try {
    process.kill(-pid, 'SIGTERM');
  } catch {
    try {
      process.kill(pid, 'SIGTERM');
    } catch {
      // already gone
    }
  }
  rmSync(PIDFILE, { force: true });
  console.log('server stopped');
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const commands = { snapshot, seed, start, stop };
  const cmd = commands[process.argv[2]];
  if (!cmd) {
    console.log('usage: node scripts/app.mjs snapshot|seed|start|stop');
    process.exit(1);
  }
  await cmd();
}
