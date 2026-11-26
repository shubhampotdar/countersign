import express from 'express';
import path from 'node:path';
import { existsSync } from 'node:fs';
import { createServices } from './services';
import { apiRouter } from './api';
import { APP_NAME } from '../shared/glossary';

const PORT = Number(process.env.PORT ?? 4300);

export function createApp() {
  const { wf } = createServices();
  const app = express();
  app.use(express.json({ limit: '5mb' }));
  app.use('/api', apiRouter(wf));
  // COUNTERSIGN_DIST lets a test run serve its own build without touching the demo's
  const dist = path.resolve(process.cwd(), process.env.COUNTERSIGN_DIST ?? 'dist/web');
  if (existsSync(dist)) {
    app.use(express.static(dist, { index: false, maxAge: '1h' }));
    app.get(/^(?!\/api).*/, (_req, res) => res.sendFile(path.join(dist, 'index.html')));
  }
  return { app, wf };
}

if (import.meta.url === `file://${process.argv[1]}` || process.argv[1]?.endsWith('server/index.ts')) {
  const { app, wf } = createApp();
  app.listen(PORT, () => {
    console.log(`\n  ${APP_NAME} is running:  http://localhost:${PORT}\n  storage: ${wf.storage.name} · checks: ${wf.runner.name}\n`);
    // prepare open change requests in the background so first views of large workbooks are quick
    const t0 = Date.now();
    void wf.warmUp().then(() => console.log(`  open change requests prepared in ${((Date.now() - t0) / 1000).toFixed(1)} s`));
  });
}
