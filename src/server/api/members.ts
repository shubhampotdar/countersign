/** Routes for the members of a workspace and their roles (D8). */
import * as api from '../../shared/api/members';
import type { IdentityCore } from '../auth/core';
import { changeMemberRole, listMembers, removeMember } from '../auth/members';
import { WORKSPACE_ACTIONS } from '../auth/policy';
import { HttpError } from '../errors';
import { inWorkspace, SIGNED_IN, workspaceAt, workspaceFor } from './access';
import { offsetPage } from './paging';
import { OK, type Route, route } from './route';

export function memberRoutes(core: IdentityCore): Route[] {
  return [
    // only people who share a workspace with the person asking, so nobody can list the instance
    route(api.listPeople, SIGNED_IN, ({ query, actor }) => {
      const words = query.q?.split(/\s+/).filter(Boolean).slice(0, 10) ?? [];
      if (query.can && query.workspace === undefined)
        throw new HttpError('invalid_request', 'Name the workspace whose members may review.');
      if (query.workspace === undefined)
        return offsetPage(query, (offset, limit) =>
          core.db.users.colleaguesPage(actor(), words, offset, limit),
        );
      const { id } = workspaceFor(core.db, actor(), 'read', query.workspace);
      const roles = query.can ? WORKSPACE_ACTIONS[query.can] : null;
      return offsetPage(query, (offset, limit) =>
        core.db.users.membersPage(id, roles, words, offset, limit),
      );
    }),

    route(api.listMembers, inWorkspace('read', workspaceAt()), (ctx) =>
      offsetPage(ctx.query, (offset, limit) => listMembers(core, ctx.params.id, offset, limit)),
    ),

    route(api.changeMemberRole, inWorkspace('administer', workspaceAt()), (ctx) =>
      changeMemberRole(
        core,
        { userId: ctx.actor(), client: ctx.client },
        ctx.params.id,
        ctx.params.userId,
        ctx.body.role,
      ),
    ),

    route(api.removeMember, inWorkspace('administer', workspaceAt()), (ctx) => {
      removeMember(
        core,
        { userId: ctx.actor(), client: ctx.client },
        ctx.params.id,
        ctx.params.userId,
      );
      return OK;
    }),
  ];
}
