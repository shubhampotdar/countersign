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
import { OK, type Route, route } from './route';

export function identityRoutes(core: IdentityCore): Route[] {
  return [
    route(api.setup, async (ctx) => {
      const userId = await setup(core, ctx.body, ctx.client);
      ctx.signIn(userId);
      return me(core, userId);
    }),

    route(api.signIn, async (ctx) => {
      const userId = await signIn(core, ctx.body, ctx.client);
      ctx.signIn(userId);
      return me(core, userId);
    }),

    route(api.signOut, (ctx) => {
      ctx.signOut();
      return OK;
    }),

    route(api.getMe, (ctx) => me(core, ctx.actor())),

    route(api.updateProfile, (ctx) => updateProfile(core, ctx.actor(), ctx.body)),

    route(api.changePassword, async (ctx) => {
      const current = ctx.auth?.via === 'session' ? ctx.auth.sessionId : null;
      await changePassword(core, ctx.actor(), current, ctx.body);
      return OK;
    }),

    route(api.requestPasswordReset, (ctx) => requestPasswordReset(core, ctx.client)),

    route(api.lookUpPasswordReset, (ctx) => lookUpPasswordReset(core, ctx.body.token, ctx.client)),

    route(api.completePasswordReset, async (ctx) => {
      const userId = await completePasswordReset(core, ctx.body, ctx.client);
      ctx.signIn(userId);
      return me(core, userId);
    }),
  ];
}
