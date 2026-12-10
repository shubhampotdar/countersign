/** Routes for a person's own API tokens. */
import * as api from '../../shared/api/tokens';
import { createToken, listTokens, revokeToken } from '../auth/api-tokens';
import type { IdentityCore } from '../auth/core';
import { SIGNED_IN } from './access';
import { pageOf } from './paging';
import { OK, type Route, route } from './route';

export function tokenRoutes(core: IdentityCore): Route[] {
  return [
    route(api.listTokens, SIGNED_IN, (ctx) => pageOf(listTokens(core, ctx.actor()), ctx.query)),

    route(api.createToken, SIGNED_IN, (ctx) => {
      const created = createToken(core, ctx.actor(), ctx.body);
      const { token } = created;
      ctx.audit({
        action: 'token-created',
        target: { type: 'token', id: token.id, label: token.name },
        detail: { scope: token.scope, expiresAt: token.expiresAt },
      });
      return created;
    }),

    route(api.revokeToken, SIGNED_IN, (ctx) => {
      const row = core.db.apiTokens.get(ctx.params.id);
      revokeToken(core, ctx.actor(), ctx.params.id);
      ctx.audit({
        action: 'token-revoked',
        target: { type: 'token', id: ctx.params.id, label: row?.name ?? '' },
      });
      return OK;
    }),
  ];
}
