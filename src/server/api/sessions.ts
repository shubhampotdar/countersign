/**
 * Routes for a person's own sessions. The demo's sample people are shared by
 * every visitor, so their sessions are not listed or ended there: that would
 * show one visitor another's address, or sign them out.
 */
import * as api from '../../shared/api/sessions';
import { type IdentityCore, notInDemo } from '../auth/core';
import { listSessions } from '../auth/sessions';
import { HttpError } from '../errors';
import { pageOf } from './paging';
import { OK, type Route, route } from './route';
import { SIGNED_IN } from './access';

export function sessionRoutes(core: IdentityCore): Route[] {
  return [
    route(api.listSessions, SIGNED_IN, (ctx) => {
      notInDemo(core, 'Session lists');
      const current = ctx.auth?.via === 'session' ? ctx.auth.sessionId : null;
      return pageOf(listSessions(core, ctx.actor(), current), ctx.query);
    }),

    route(api.endSession, SIGNED_IN, (ctx) => {
      notInDemo(core, 'Session lists');
      if (ctx.auth?.via === 'session' && ctx.auth.sessionId === ctx.params.id) ctx.signOut();
      else if (!core.db.sessions.delete(ctx.params.id, ctx.actor()))
        throw new HttpError('not_found', 'You have no session with this id.');
      return OK;
    }),

    route(api.endOtherSessions, SIGNED_IN, (ctx) => {
      notInDemo(core, 'Session lists');
      const current = ctx.auth?.via === 'session' ? ctx.auth.sessionId : null;
      return { ended: core.db.sessions.deleteAllOf(ctx.actor(), current) };
    }),
  ];
}
