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
import { offsetPage } from './paging';
import { withUsers } from './views';
import { OK, type Route, route } from './route';
import { invitationAt, inWorkspace, PUBLIC, workspaceAt } from './access';

export function invitationRoutes(core: IdentityCore): Route[] {
  return [
    route(api.listInvitations, inWorkspace('administer', workspaceAt()), (ctx) =>
      withUsers(
        core,
        ctx.params.id,
        offsetPage(ctx.query, (offset, limit) =>
          listInvitations(core, ctx.params.id, offset, limit),
        ),
      ),
    ),

    route(api.createInvitation, inWorkspace('administer', workspaceAt()), (ctx) => {
      const created = createInvitation(core, ctx.actor(), ctx.params.id, ctx.body, ctx.origin);
      const { invitation } = created;
      ctx.audit({
        action: 'invitation-created',
        target: { type: 'invitation', id: invitation.id, label: invitation.email },
        workspaceId: invitation.workspaceId,
        detail: { role: invitation.role, expiresAt: invitation.expiresAt },
      });
      return created;
    }),

    route(api.revokeInvitation, inWorkspace('administer', invitationAt()), (ctx) => {
      notInDemo(core, 'Invitations');
      const [{ workspace }] = ctx.found;
      const row = core.db.invitations.get(ctx.params.id);
      revokeInvitation(core, ctx.params.id);
      ctx.audit({
        action: 'invitation-revoked',
        target: { type: 'invitation', id: ctx.params.id, label: row?.email ?? '' },
        workspaceId: workspace.id,
        detail: { role: row?.role ?? null },
      });
      return OK;
    }),

    route(api.lookUpInvitation, PUBLIC, (ctx) =>
      lookUpInvitation(core, ctx.body.token, ctx.client),
    ),

    route(
      api.acceptInvitation,
      PUBLIC,
      async (ctx) => {
        // only a person in the browser accepts: a token never changes who has access (D7)
        const signedIn = ctx.auth?.via === 'session' ? ctx.auth.user.id : null;
        // a new account's session goes in the write that makes it
        ctx.onCommit((accepted: { userId: string; workspaceId: number; created: boolean }) => {
          if (accepted.created) ctx.signIn(accepted.userId);
          return { me: me(core, accepted.userId), workspaceId: accepted.workspaceId };
        });
        await acceptInvitation(core, ctx.body, signedIn, ctx.client);
        return ctx.committed();
      },
      { writes: 'settles' },
    ),
  ];
}
