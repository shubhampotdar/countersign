/** Routes for a person's own API tokens. */
import * as api from '../../shared/api/tokens';
import { createToken, listTokens, revokeToken } from '../auth/api-tokens';
import type { IdentityCore } from '../auth/core';
import { pageOf } from './paging';
import { OK, type Route, route } from './route';

export function tokenRoutes(core: IdentityCore): Route[] {
  return [
    route(api.listTokens, (ctx) => pageOf(listTokens(core, ctx.actor()), ctx.query)),

    route(api.createToken, (ctx) => createToken(core, ctx.actor(), ctx.body)),

    route(api.revokeToken, (ctx) => {
      revokeToken(core, ctx.actor(), ctx.params.id);
      return OK;
    }),
  ];
}
