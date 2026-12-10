/** Routes for the members of a workspace and their roles (D8). */
import * as api from '../../shared/api/members';
import type { IdentityCore } from '../auth/core';
import { changeMemberRole, listMembers, removeMember } from '../auth/members';
import { inWorkspace, workspaceAt } from './access';
import { pageOf } from './paging';
import { OK, type Route, route } from './route';

export function memberRoutes(core: IdentityCore): Route[] {
  return [
    route(api.listMembers, inWorkspace('read', workspaceAt()), (ctx) =>
      pageOf(listMembers(core, ctx.params.id), ctx.query),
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
