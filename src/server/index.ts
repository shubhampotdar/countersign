/**
 * The HTTP server: the JSON API under /api and the built web app for every
 * other path. `createApp` is also what the tests and the Vercel entry use.
 *
 * Environment:
 *   PORT               port to listen on (default 4300)
 *   COUNTERSIGN_DATA   folder for the database and file blobs (default ./data)
 *   COUNTERSIGN_DIST   folder of the built web app (default ./dist/web)
 */
import { existsSync } from 'node:fs';
import path from 'node:path';
import express, { type NextFunction, type Request, type Response } from 'express';
import { APP_NAME } from '../shared/glossary';
import { apiRouter } from './api';
import { createServices } from './services';
import type { Workflow } from './workflow';

const DEFAULT_PORT = 4300;
const PORT = Number(process.env.PORT ?? DEFAULT_PORT);
/** The built assets have content hashes in their names; index.html is sent fresh each time. */
const STATIC_MAX_AGE = '1h';

/** Answer anything outside /api that failed in plain words; never send a stack trace to the browser. */
function plainErrorHandler(err: unknown, _req: Request, res: Response, _next: NextFunction): void {
  const { status: raw, statusCode } = (err ?? {}) as { status?: unknown; statusCode?: unknown };
  const status = Number(raw ?? statusCode) || 500;
  if (status >= 500) console.error(err);
  if (res.headersSent) return;
  let message = 'Something went wrong on the server. The details are in the server log.';
  if (status === 404) message = 'Not found.';
  else if (status < 500) message = 'Bad request.';
  res.status(status).type('text/plain').send(message);
}

export function createApp(): { app: express.Express; wf: Workflow } {
  const { wf } = createServices();
  const app = express();
  app.use('/api', apiRouter(wf));
  // COUNTERSIGN_DIST lets a test run serve its own build without touching the demo's
  const dist = path.resolve(process.cwd(), process.env.COUNTERSIGN_DIST ?? 'dist/web');
  if (existsSync(dist)) {
    app.use(express.static(dist, { index: false, maxAge: STATIC_MAX_AGE }));
    // `root` applies the dotfile rule to the requested path only, so a checkout under ~/.work/ is still served
    app.get(/^(?!\/api).*/, (_req, res, next) => {
      res.sendFile('index.html', { root: dist }, (err) => {
        if (err) next(err);
      });
    });
  }
  app.use(plainErrorHandler);
  return { app, wf };
}

function isEntryPoint(): boolean {
  const script = process.argv[1] ?? '';
  return import.meta.url === `file://${script}` || script.endsWith('server/index.ts');
}

if (isEntryPoint()) {
  const { app, wf } = createApp();
  app.listen(PORT, () => {
    console.log(`\n  ${APP_NAME} is running:  http://localhost:${PORT}`);
    console.log(`  storage: ${wf.storage.name} · checks: ${wf.runner.name}\n`);
    // prepare open change requests in the background so first views of large workbooks are quick
    const started = Date.now();
    wf.warmUp()
      .then(() => {
        const seconds = ((Date.now() - started) / 1000).toFixed(1);
        console.log(`  open change requests prepared in ${seconds} s`);
      })
      .catch((e: unknown) => console.error('Preparing open change requests failed:', e));
  });
}
