/**
 * Health endpoints for a load balancer or an orchestrator (D24). `/healthz`
 * says the process answers; `/readyz` says it should be sent work: the
 * database answers, the engine has workers, and it is not shutting down.
 * Neither needs a sign-in, and neither says more than that.
 */
import { Router } from 'express';
import type { Db } from '../db';
import type { EngineWork } from '../work/engine-work';

export interface Readiness {
  db: Db;
  engine: EngineWork;
  /** true from the moment the server starts shutting down */
  draining: () => boolean;
}

export function probes({ db, engine, draining }: Readiness): Router {
  const router = Router();
  router.get('/healthz', (_req, res) => {
    res.setHeader('Cache-Control', 'no-store');
    res.json({ status: 'ok' });
  });
  router.get('/readyz', (_req, res) => {
    res.setHeader('Cache-Control', 'no-store');
    const problem = draining()
      ? 'shutting down'
      : !db.ping()
        ? 'database'
        : !engine.ready()
          ? 'engine'
          : null;
    if (problem) res.status(503).json({ status: 'unavailable', reason: problem });
    else res.json({ status: 'ok' });
  });
  return router;
}
