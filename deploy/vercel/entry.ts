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
import { loadConfig } from '../../src/server/config';
import { createLogger } from '../../src/server/log';
import { openServices } from '../../src/server/services';

const LIVE = '/tmp/countersign';
const config = loadConfig({
  ...process.env,
  // the hosted demo: sample people, no accounts (D9)
  COUNTERSIGN_DEMO: process.env.COUNTERSIGN_DEMO ?? 'true',
  COUNTERSIGN_DATA: LIVE,
  // the web app is served by Vercel's CDN, not by Express
  COUNTERSIGN_DIST: '/nonexistent',
});
if (!existsSync(config.databaseFile)) {
  mkdirSync(LIVE, { recursive: true });
  cpSync(path.join(process.cwd(), 'seed-data'), LIVE, { recursive: true });
}
const log = createLogger(config.logLevel);
const app = createApp({ config, services: openServices(config, log), log });

export default function handler(req: IncomingMessage, res: ServerResponse): void {
  return app(req as never, res as never);
}
