/** Routes for the first administrator, signing in and out, the signed-in person, and passwords. */
import * as api from '../../shared/api/identity';
import {
  changePassword,
  completePasswordReset,
  lookUpPasswordReset,
  me,
  requestPasswordReset,
  setup,
  signIn,
  updateProfile,
} from '../auth/accounts';
import type { IdentityCore } from '../auth/core';
import { PUBLIC, SIGNED_IN } from './access';
import { OK, type Route, route } from './route';

export function identityRoutes(core: IdentityCore): Route[] {
  return [
    route(api.setup, PUBLIC, async (ctx) => {
      const userId = await setup(core, ctx.body, ctx.client);
      ctx.signIn(userId);
      return me(core, userId);
    }),

    route(api.signIn, PUBLIC, async (ctx) => {
      const userId = await signIn(core, ctx.body, ctx.client);
      ctx.signIn(userId);
      return me(core, userId);
    }),

    route(api.signOut, PUBLIC, (ctx) => {
      ctx.signOut();
      return OK;
    }),

    route(api.getMe, SIGNED_IN, (ctx) => me(core, ctx.actor())),

    route(api.updateProfile, SIGNED_IN, (ctx) => updateProfile(core, ctx.actor(), ctx.body)),

    route(api.changePassword, SIGNED_IN, async (ctx) => {
      const current = ctx.auth?.via === 'session' ? ctx.auth.sessionId : null;
      await changePassword(core, ctx.actor(), current, ctx.body, ctx.client);
      return OK;
    }),

    route(api.requestPasswordReset, PUBLIC, (ctx) => {
      requestPasswordReset(core, ctx.client, ctx.body.email, ctx.origin);
      return OK;
    }),

    route(api.lookUpPasswordReset, PUBLIC, (ctx) =>
      lookUpPasswordReset(core, ctx.body.token, ctx.client),
    ),

    route(api.completePasswordReset, PUBLIC, async (ctx) => {
      const userId = await completePasswordReset(core, ctx.body, ctx.client);
      ctx.signIn(userId);
      return me(core, userId);
    }),
  ];
}
