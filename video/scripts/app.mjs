/**
 * A private, frozen copy of the Countersign app for recording.
 *
 *   node scripts/app.mjs snapshot   copy ../poc (minus node_modules, data, dist) into work/app and build the web app
 *   node scripts/app.mjs seed       wipe work/data and seed the demo data into it
 *   node scripts/app.mjs start      start the server on port 4320 (waits until it answers), prints its pid
 *   node scripts/app.mjs stop       stop that server
 *
 * The public demo on port 4300 and ../poc itself are never written to. The copy shares ../poc/node_modules
 * through a symlink. Everything the recording creates lands in work/data.
 */
import { spawn, spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, openSync, readFileSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const VIDEO = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const POC = path.resolve(VIDEO, '../poc');
export const WORK = path.join(VIDEO, 'work');
export const APP = path.join(WORK, 'app');
export const DATA = path.join(WORK, 'data');
export const PORT = Number(process.env.VIDEO_PORT ?? 4320);
export const BASE = `http://localhost:${PORT}`;
const PIDFILE = path.join(WORK, 'server.pid');

if (PORT === 4300 || PORT === 4310) throw new Error('Ports 4300 and 4310 belong to other runs; use 4320.');
const env = { ...process.env, PORT: String(PORT), COUNTERSIGN_DATA: DATA, NODE_OPTIONS: '--disable-warning=ExperimentalWarning' };
const run = (cmd, args, cwd = APP) => {
  const r = spawnSync(cmd, args, { cwd, stdio: 'inherit', env });
  if (r.status !== 0) throw new Error(`${cmd} ${args.join(' ')} failed (${r.status})`);
};

export function snapshot() {
  mkdirSync(APP, { recursive: true });
  run('rsync', ['-a', '--delete', '--exclude', 'node_modules', '--exclude', 'data', '--exclude', 'dist',
    '--exclude', 'docs/screenshots', `${POC}/`, `${APP}/`], VIDEO);
  const nm = path.join(APP, 'node_modules');
  if (!existsSync(nm)) symlinkSync(path.join(POC, 'node_modules'), nm);
  run('npx', ['vite', 'build', '--logLevel', 'warn']);
  writeFileSync(path.join(WORK, 'snapshot.txt'), `${new Date().toISOString()}\n`);
  console.log(`snapshot of ../poc in ${path.relative(VIDEO, APP)}`);
}

export function seed() {
  stop();
  rmSync(DATA, { recursive: true, force: true });
  mkdirSync(DATA, { recursive: true });
  run('npx', ['tsx', 'scripts/seed.ts', '--force']);
}

export async function start() {
  try { await fetch(`${BASE}/api/bootstrap`); console.log(`already running on ${BASE}`); return; } catch {}
  const log = openSync(path.join(WORK, 'server.log'), 'a');
  const child = spawn('npx', ['tsx', 'src/server/index.ts'], { cwd: APP, env, stdio: ['ignore', log, log], detached: true });
  child.unref();
  writeFileSync(PIDFILE, String(child.pid));
  for (let i = 0; i < 80; i++) {
    try { const r = await fetch(`${BASE}/api/bootstrap`); if (r.ok) { console.log(`server on ${BASE} (pid ${child.pid})`); return; } } catch {}
    await new Promise((r) => setTimeout(r, 500));
  }
  throw new Error(`server did not start; see ${path.join(WORK, 'server.log')}`);
}

export function stop() {
  if (!existsSync(PIDFILE)) return;
  const pid = Number(readFileSync(PIDFILE, 'utf8'));
  try { process.kill(-pid, 'SIGTERM'); } catch { try { process.kill(pid, 'SIGTERM'); } catch {} }
  rmSync(PIDFILE, { force: true });
  console.log('server stopped');
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const cmd = process.argv[2];
  if (cmd === 'snapshot') snapshot();
  else if (cmd === 'seed') seed();
  else if (cmd === 'start') await start();
  else if (cmd === 'stop') stop();
  else { console.log('usage: node scripts/app.mjs snapshot|seed|start|stop'); process.exit(1); }
}
