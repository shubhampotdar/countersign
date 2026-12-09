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
import os from 'node:os';
import path from 'node:path';
import { launch, type Browser, type Page } from 'puppeteer-core';

export const PORT = portFrom(process.env.E2E_PORT, 4310);
export const BASE = `http://localhost:${PORT}`;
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

const env = {
  ...process.env,
  PORT: String(PORT),
  COUNTERSIGN_DATA: DATA,
  COUNTERSIGN_DIST: DIST,
  NODE_OPTIONS: '--disable-warning=ExperimentalWarning',
};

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
let server: ChildProcess | null = null;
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

/** Starts the app server, logging to the data folder, and waits until it answers. */
export async function startServer(): Promise<void> {
  const log = openSync(SERVER_LOG, 'a');
  server = spawn('npx', ['tsx', 'src/server/index.ts'], { env, stdio: ['ignore', log, log] });
  server.on('exit', (code, signal) => {
    if (!shuttingDown) {
      console.error(`\nSERVER EXITED (code ${code}, signal ${signal}); see ${SERVER_LOG}`);
    }
  });
  for (let i = 0; i < SERVER_POLLS; i++) {
    try {
      await fetch(`${BASE}/api/bootstrap`);
      break;
    } catch {
      await sleep(SERVER_POLL_MS);
    }
  }
}

export function stopServer(): void {
  shuttingDown = true;
  server?.kill();
}

// ------------------------------------------------------------------ browser
export function chromePath(): string {
  const found = process.env.CHROME_PATH ?? CHROME_PATHS.find((candidate) => existsSync(candidate));
  if (!found) throw new Error('Google Chrome not found; set CHROME_PATH.');
  return found;
}

/** Headless Chrome with one page, acting as Marcus unless a test has switched person. */
export async function openBrowser(
  executablePath: string,
): Promise<{ browser: Browser; page: Page }> {
  const browser = await launch({
    executablePath,
    headless: true,
    defaultViewport: { width: 1440, height: 900, deviceScaleFactor: 1.5 },
  });
  const page = await browser.newPage();
  page.setDefaultTimeout(DEFAULT_TIMEOUT_MS);
  page.setDefaultNavigationTimeout(DEFAULT_TIMEOUT_MS);
  page.on('pageerror', recordPageError);
  page.on('console', (message) => {
    if (message.type() === 'error') console.error('console error:', message.text());
  });
  await page.evaluateOnNewDocument(() => {
    if (!localStorage.getItem('countersign.user')) {
      localStorage.setItem('countersign.user', 'marcus');
    }
  });
  return { browser, page };
}
