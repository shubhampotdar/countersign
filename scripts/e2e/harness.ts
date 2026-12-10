/**
 * What the end-to-end run stands on: its own copy of the demo data and of the
 * web build, the app server started on its own port, a headless Chrome, and the
 * log of passed checks that ends up in test-results/e2e-<port>/e2e-results.txt.
 *
 * The port is E2E_PORT (default 4310), and every folder the run writes is named
 * after it, so two runs on different ports can go side by side.
 */
import { spawn, spawnSync, type ChildProcess } from 'node:child_process';
import { existsSync, mkdirSync, openSync, readdirSync, rmSync, unlinkSync } from 'node:fs';
import { createServer } from 'node:net';
import os from 'node:os';
import path from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { launch, type Browser, type Page } from 'puppeteer-core';
import { DATABASE_FILE } from '../../src/server/db';

export const PORT = portFrom(process.env.E2E_PORT, 4310);
/**
 * The address the server listens on by default, used for pages, API calls and the cookie alike: the
 * Origin a page sends must match where it was loaded from, and "localhost" may resolve to ::1.
 */
export const HOST = '127.0.0.1';
export const BASE = `http://${HOST}:${PORT}`;
/** The run's own data folder, so it never touches the demo database in data/. */
export const DATA = path.join(os.tmpdir(), `countersign-e2e-${PORT}`);
/** Screenshots and the log of passed checks. */
const RESULTS = path.resolve('test-results', `e2e-${PORT}`);
export const SHOTS = path.join(RESULTS, 'screenshots');
export const RESULTS_FILE = path.join(RESULTS, 'e2e-results.txt');
/** The committed sample files for the "download, edit, upload" walkthrough. */
export const DEMO = path.resolve('examples');
// the run serves its own fresh build, so it never replaces the one a running demo serves
const DIST = path.join('dist-e2e', String(PORT), 'web');
const SERVER_LOG = path.join(DATA, 'server.log');

// the server is polled every half second for up to 30 seconds while it starts
const SERVER_POLL_MS = 500;
const SERVER_POLLS = 60;
const DEFAULT_TIMEOUT_MS = 30000;

const CHROME_PATHS = [
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
  '/usr/bin/google-chrome',
  '/usr/bin/chromium',
];

/** What a server of the run is started with: its port and data folder, and whether it runs the demo. */
export interface ServerSetup {
  port: number;
  data: string;
  demo: boolean;
  /** settings this server alone runs with (a lowered limit) */
  env?: Readonly<Record<string, string>>;
}

/** The run's main server: the seeded demo, whose sample people sign in without a password. */
const MAIN: ServerSetup = { port: PORT, data: DATA, demo: true };

/** The environment the app's server and its operator commands run with. */
export function serverEnv({ port, data, demo, env: own = {} }: ServerSetup): NodeJS.ProcessEnv {
  return {
    ...process.env,
    PORT: String(port),
    COUNTERSIGN_DATA: data,
    COUNTERSIGN_DIST: DIST,
    COUNTERSIGN_DEMO: demo ? 'true' : 'false',
    // this machine only, whatever the environment the suite was started from says
    COUNTERSIGN_HOST: HOST,
    // the webhook flow's listener runs on this machine
    COUNTERSIGN_WEBHOOKS_ALLOW_PRIVATE: 'true',
    // where the browser opens it, so links the operator commands print point there too
    COUNTERSIGN_BASE_URL: `http://${HOST}:${port}`,
    NODE_OPTIONS: '--disable-warning=ExperimentalWarning',
    ...own,
  };
}
const env = serverEnv(MAIN);

/** A TCP port from the environment, or the fallback when the variable is not set. */
function portFrom(value: string | undefined, fallback: number): number {
  if (value === undefined || value === '') return fallback;
  const port = Number(value);
  if (!Number.isInteger(port) || port < 1 || port > 65535) {
    throw new Error(`E2E_PORT must be a port number, not "${value}"`);
  }
  return port;
}

export const sleep = (ms: number): Promise<void> =>
  new Promise((resolve) => setTimeout(resolve, ms));

// ------------------------------------------------------------------ the log of checks
const results: string[] = [];

export function ok(message: string): void {
  results.push(`✔ ${message}`);
  console.log(`  ✔ ${message}`);
}

export function assert(condition: unknown, message: string): asserts condition {
  if (!condition) throw new Error(`Assertion failed: ${message}`);
  ok(message);
}

function recordPageError(error: unknown): void {
  console.error('PAGE ERROR', error);
  results.push(`✘ page error: ${error}`);
}

export function passedCount(): number {
  return results.filter((line) => line.startsWith('✔')).length;
}

export function resultsLog(): string {
  return `${new Date().toISOString()}\n${results.join('\n')}\n`;
}

// ------------------------------------------------------------------ data, build and server
const servers: ChildProcess[] = [];
let shuttingDown = false;

/** Fresh data and screenshot folders, the demo data seeded into the data folder, a fresh web build. */
export function prepare(): void {
  rmSync(DATA, { recursive: true, force: true });
  mkdirSync(DATA, { recursive: true });
  mkdirSync(SHOTS, { recursive: true });
  for (const name of readdirSync(SHOTS)) {
    if (name.endsWith('.png')) unlinkSync(path.join(SHOTS, name));
  }
  console.log('Seeding a fresh copy of the demo data…');
  const seed = spawnSync('npx', ['tsx', 'scripts/seed.ts', '--force'], { stdio: 'inherit', env });
  if (seed.status !== 0) throw new Error('seed failed');
  console.log('Building the web app…');
  const build = spawnSync(
    'npx',
    ['vite', 'build', '--logLevel', 'warn', '--outDir', path.resolve(DIST), '--emptyOutDir'],
    { stdio: 'inherit', env },
  );
  if (build.status !== 0 || !existsSync(path.join(DIST, 'index.html'))) {
    throw new Error('web build failed');
  }
}

/**
 * Starts an app server (the main one unless told otherwise), logging to its data folder, and
 * waits until it answers. Returns its address.
 */
/** Whether nothing listens on `port` here: found by listening on it for a moment. */
function portFree(port: number): Promise<boolean> {
  return new Promise((resolve) => {
    const probe = createServer();
    probe.once('error', () => resolve(false));
    probe.listen(port, HOST, () => probe.close(() => resolve(true)));
  });
}

export async function startServer(setup: ServerSetup = MAIN): Promise<string> {
  // a server already there would answer for ours; it is not this run's to stop
  if (!(await portFree(setup.port))) {
    throw new Error(
      `Port ${setup.port} is in use by another program, and the suite needs it (it uses E2E_PORT and the two ports after it). Stop that program, or set E2E_PORT to a port with the two after it free.`,
    );
  }
  mkdirSync(setup.data, { recursive: true });
  const logFile = setup === MAIN ? SERVER_LOG : path.join(setup.data, 'server.log');
  const log = openSync(logFile, 'a');
  const server = spawn('npx', ['tsx', 'src/server/index.ts'], {
    env: serverEnv(setup),
    stdio: ['ignore', log, log],
  });
  servers.push(server);
  server.on('exit', (code, signal) => {
    if (!shuttingDown) {
      console.error(`\nSERVER EXITED (code ${code}, signal ${signal}); see ${logFile}`);
    }
  });
  const base = `http://${HOST}:${setup.port}`;
  for (let i = 0; i < SERVER_POLLS; i++) {
    try {
      await fetch(`${base}/api/instance`);
      return base;
    } catch {
      await sleep(SERVER_POLL_MS);
    }
  }
  throw new Error(`the server on port ${setup.port} did not start; see ${logFile}`);
}

/** A second server for the run on the next port, on an empty data folder, without the demo. */
export async function startFreshServer(): Promise<{ base: string; setup: ServerSetup }> {
  const setup: ServerSetup = { port: PORT + 1, data: `${DATA}-fresh`, demo: false };
  rmSync(setup.data, { recursive: true, force: true });
  return { base: await startServer(setup), setup };
}

/** How many cells a merge may work on, on the small-budget server: less than any sample file. */
export const SMALL_MERGE_BUDGET = 20;

/**
 * A third server on the port after that, with the demo's data and a merge budget smaller than
 * any sample file, so every merge on it is refused as too large. Its own, so no other flow's
 * merges are touched.
 */
export async function startSmallBudgetServer(): Promise<string> {
  const setup: ServerSetup = {
    port: PORT + 2,
    data: `${DATA}-small-budget`,
    demo: true,
    env: { COUNTERSIGN_LIMIT_MERGE_CELLS: String(SMALL_MERGE_BUDGET) },
  };
  rmSync(setup.data, { recursive: true, force: true });
  mkdirSync(setup.data, { recursive: true });
  const seed = spawnSync('npx', ['tsx', 'scripts/seed.ts', '--force'], {
    stdio: 'inherit',
    env: serverEnv(setup),
  });
  if (seed.status !== 0) throw new Error('seeding the small-budget server failed');
  return startServer(setup);
}

export function stopServer(): void {
  shuttingDown = true;
  for (const server of servers) server.kill();
}

/**
 * The key the run's database signs download stamps with. The seed sets the demo's fixed public
 * key, so the suite can check that a stamp verifies, as the server will when the copy comes back.
 */
export function stampKey(): string {
  const db = new DatabaseSync(path.join(DATA, DATABASE_FILE), { readOnly: true });
  try {
    const row = db.prepare("SELECT value FROM instance_keys WHERE name = 'stamp-hmac'").get();
    if (typeof row?.value !== 'string') throw new Error('the seeded database has no stamp key');
    return row.value;
  } finally {
    db.close();
  }
}

// ------------------------------------------------------------------ browser
export function chromePath(): string {
  const found = process.env.CHROME_PATH ?? CHROME_PATHS.find((candidate) => existsSync(candidate));
  if (!found) throw new Error('Google Chrome not found; set CHROME_PATH.');
  return found;
}

/** A page with the run's timeouts and error logging. */
export function watched(page: Page): Page {
  page.setDefaultTimeout(DEFAULT_TIMEOUT_MS);
  page.setDefaultNavigationTimeout(DEFAULT_TIMEOUT_MS);
  page.on('pageerror', recordPageError);
  page.on('console', (message) => {
    if (message.type() === 'error') console.error('console error:', message.text());
  });
  return page;
}

/** Headless Chrome with one page, signed in as the sample person whose session is `session`. */
export async function openBrowser(
  executablePath: string,
  session: string,
): Promise<{ browser: Browser; page: Page }> {
  const browser = await launch({
    executablePath,
    headless: true,
    defaultViewport: { width: 1440, height: 900, deviceScaleFactor: 1.5 },
  });
  const page = watched(await browser.newPage());
  const [name, value] = session.split('=');
  await browser.setCookie({ name, value, domain: HOST, path: '/', httpOnly: true });
  return { browser, page };
}
