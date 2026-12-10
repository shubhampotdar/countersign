/** Routes for the members of a workspace and their roles (D8). */
import * as api from '../../shared/api/members';
import type { IdentityCore } from '../auth/core';
import { changeMemberRole, listMembers, removeMember } from '../auth/members';
import { inWorkspace, SIGNED_IN, workspaceAt } from './access';
import { offsetPage } from './paging';
import { OK, type Route, route } from './route';

export function memberRoutes(core: IdentityCore): Route[] {
  return [
    // only people who share a workspace with the person asking, so nobody can list the instance
    route(api.listPeople, SIGNED_IN, ({ query, actor }) =>
      offsetPage(query, (offset, limit) =>
        core.db.users.colleaguesPage(
          actor(),
          query.q?.split(/\s+/).filter(Boolean).slice(0, 10) ?? [],
          offset,
          limit,
        ),
      ),
    ),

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
