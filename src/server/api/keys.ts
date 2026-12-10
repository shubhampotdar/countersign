/**
 * What became of a write sent with an `Idempotency-Key`: the caller's own
 * keys only. Another person's key answers as an unknown one does, so it says
 * nothing about whether their request happened.
 */
import * as api from '../../shared/api/idempotency';
import type { Workflow } from '../workflow';
import { SIGNED_IN } from './access';
import { type Route, route } from './route';

export function keyRoutes(wf: Workflow): Route[] {
  return [
    route(api.getKeyOutcome, SIGNED_IN, (ctx): api.KeyOutcome => {
      const found = wf.db.idempotency.outcome(ctx.actor(), ctx.params.key, Date.now());
      return found.state === 'done'
        ? { state: 'done', status: found.status, body: JSON.parse(found.body) as unknown }
        : found;
    }),
  ];
}
