/**
 * What became of a write sent with an `Idempotency-Key`: the caller's own
 * keys only. Another person's key answers as an unknown one does, so it says
 * nothing about whether their request happened.
 */
import * as api from '../../shared/api/idempotency';
import { actorOf } from '../auth/actor';
import { decide } from '../auth/policy';
import type { Db } from '../db';
import type { Workflow } from '../workflow';
import { resourceOf, SIGNED_IN } from './access';

/** Whether `userId` may still open the workspace a kept answer was written in. */
function mayOpen(db: Db, userId: string, workspaceId: number | null): boolean {
  // kept before answers named their workspace: said to be done, without the body
  if (workspaceId === null) return false;
  const workspace = db.workspaces.get(workspaceId);
  return !!workspace && !decide(actorOf(db, userId), 'read', resourceOf({ workspace }));
}
import { type Route, route } from './route';

export function keyRoutes(wf: Workflow): Route[] {
  return [
    route(api.getKeyOutcome, SIGNED_IN, (ctx): api.KeyOutcome => {
      const found = wf.db.idempotency.outcome(ctx.actor(), ctx.params.key, Date.now());
      if (found.state !== 'done') return found;
      // the write was made either way; what it names is shown only to who may still see it
      return mayOpen(wf.db, ctx.actor(), found.workspaceId)
        ? {
            state: 'done',
            status: found.status,
            body: JSON.parse(found.body) as unknown,
            canOpen: true,
          }
        : { state: 'done', status: found.status, body: null, canOpen: false };
    }),
  ];
}
