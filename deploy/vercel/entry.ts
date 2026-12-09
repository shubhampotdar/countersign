/**
 * The Countersign API as one Vercel function (the hosted demo). Bundled by deploy/vercel/build.mjs.
 *
 * Vercel functions have no lasting disk, so the demo runs on a copy of the seeded data in /tmp: on a cold start the
 * database and file store made at build time (seed-data/, next to this bundle) are copied there, and every change a
 * visitor makes lives until the function goes cold. Then the demo starts clean again.
 */
import { cpSync, existsSync, mkdirSync } from 'node:fs';
import path from 'node:path';
import type { IncomingMessage, ServerResponse } from 'node:http';

const LIVE = '/tmp/countersign';
if (!existsSync(path.join(LIVE, 'countersign.db'))) {
  mkdirSync(LIVE, { recursive: true });
  cpSync(path.join(process.cwd(), 'seed-data'), LIVE, { recursive: true });
}
process.env.COUNTERSIGN_DATA = LIVE; // read by src/server/db.ts when it loads, so set before the import below
process.env.COUNTERSIGN_DIST = '/nonexistent'; // the web app is served by Vercel's CDN, not by Express

const { createApp } = await import('../../src/server/index');
const { app } = createApp();

export default function handler(req: IncomingMessage, res: ServerResponse): void {
  return app(req as never, res as never);
}
