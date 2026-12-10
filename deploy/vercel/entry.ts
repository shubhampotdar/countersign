/**
 * The Countersign API as one Vercel function (the hosted demo). Bundled by deploy/vercel/build.mjs.
 *
 * Vercel functions have no lasting disk, so the demo runs on a copy of the seeded data in /tmp: on a cold start the
 * database and file store made at build time (seed-data/, next to this bundle) are copied there, and every change a
 * visitor makes lives until the function goes cold. Then the demo starts clean again.
 */
import { cpSync, existsSync, mkdirSync } from 'node:fs';
import type { IncomingMessage, ServerResponse } from 'node:http';
import path from 'node:path';
import { createApp } from '../../src/server/app';
import { startBackground } from '../../src/server/background';
import { loadConfig } from '../../src/server/config';
import { createLogger } from '../../src/server/log';
import { openServices } from '../../src/server/services';

const LIVE = '/tmp/countersign';
/** The hosted demo's own limits: a few seconds of engine work at most. */
const DEMO_UPLOAD_MB = 10;
const DEMO_CELLS = 50_000;

/** The deployment's production address, which Vercel sets without the scheme. */
function productionUrl(): string | undefined {
  const host = process.env.VERCEL_PROJECT_PRODUCTION_URL;
  return host ? `https://${host}` : undefined;
}

const config = loadConfig({
  ...process.env,
  // the hosted demo: sample people, no accounts (D9). Always: its data is public and resets
  COUNTERSIGN_DEMO: 'true',
  COUNTERSIGN_DATA: LIVE,
  // the web app is served by Vercel's CDN, not by Express
  COUNTERSIGN_DIST: '/nonexistent',
  // Vercel's edge is the one proxy in front, and it writes X-Forwarded-For itself: without this
  // every visitor would share one address, and with it the limit on demo sign-ins
  COUNTERSIGN_TRUST_PROXY: process.env.COUNTERSIGN_TRUST_PROXY ?? '1',
  // links and the cross-site check use the production address, not the function's own
  COUNTERSIGN_BASE_URL: process.env.COUNTERSIGN_BASE_URL ?? productionUrl(),
  // the engine runs in the request's own thread here, with no worker heap, time limit or queue to
  // stop a heavy file, so the demo takes only small ones (D9)
  COUNTERSIGN_MAX_UPLOAD_MB: process.env.COUNTERSIGN_MAX_UPLOAD_MB ?? String(DEMO_UPLOAD_MB),
  COUNTERSIGN_LIMIT_CELLS: process.env.COUNTERSIGN_LIMIT_CELLS ?? String(DEMO_CELLS),
});
if (!existsSync(config.databaseFile)) {
  mkdirSync(LIVE, { recursive: true });
  cpSync(path.join(process.cwd(), 'seed-data'), LIVE, { recursive: true });
}
const log = createLogger(config.logLevel);
// one request at a time per function instance: the engine runs in its thread, not a pool of workers
const services = openServices(config, log, { inline: true });
// notifications are written as things happen, as on a real instance; demo mode starts no
// webhooks, and sends no email unless the deployment sets COUNTERSIGN_SMTP_URL
startBackground(services, config, log);
const app = createApp({ config, services, log });

export default function handler(req: IncomingMessage, res: ServerResponse): void {
  return app(req as never, res as never);
}
