/**
 * Routes for invitations. Who may invite to a workspace is the policy's
 * (A3); until then, anyone signed in.
 */
import * as api from '../../shared/api/invitations';
import { me } from '../auth/accounts';
import { type IdentityCore, notInDemo } from '../auth/core';
import {
  acceptInvitation,
  createInvitation,
  listInvitations,
  lookUpInvitation,
  revokeInvitation,
} from '../auth/invitations';
import { pageOf } from './paging';
import { OK, type Route, route } from './route';

export function invitationRoutes(core: IdentityCore): Route[] {
  return [
    route(api.listInvitations, (ctx) => pageOf(listInvitations(core, ctx.params.id), ctx.query)),

    route(api.createInvitation, (ctx) =>
      createInvitation(core, ctx.actor(), ctx.params.id, ctx.body, ctx.origin),
    ),

    route(api.revokeInvitation, (ctx) => {
      notInDemo(core, 'Invitations');
      revokeInvitation(core, ctx.params.id);
      return OK;
    }),

    route(api.lookUpInvitation, (ctx) => lookUpInvitation(core, ctx.body.token, ctx.client)),

    route(api.acceptInvitation, async (ctx) => {
      // only a person in the browser accepts: a token never changes who has access (D7)
      const signedIn = ctx.auth?.via === 'session' ? ctx.auth.user.id : null;
      const accepted = await acceptInvitation(core, ctx.body, signedIn, ctx.client);
      if (accepted.created) ctx.signIn(accepted.userId);
      return { me: me(core, accepted.userId), workspaceId: accepted.workspaceId };
    }),
  ];
}
