/**
 * Routes for instance administrators (D8, D16): people, settings, every
 * workspace, and the audit log. Not mounted in the demo, which has no
 * administration.
 */
import * as api from '../../shared/api/admin';
import {
  adminUserOf,
  auditPage,
  createUser,
  endUserAccess,
  exportAudit,
  instanceSettings,
  listAllWorkspaces,
  listUsers,
  resetPasswordLink,
  setUserRole,
  updateInstanceSettings,
} from '../auth/admin';
import type { Doer } from '../auth/audit';
import type { Client, IdentityCore } from '../auth/core';
import { claimWorkspace } from '../auth/members';
import { instance } from './access';
import { pageOf } from './paging';
import { FileReply, type Route, route } from './route';

const ADMIN = instance('administer-instance');

/** The administrator making the request. */
function doer(ctx: { actor(): string; client: Client }): Doer & { userId: string } {
  return { userId: ctx.actor(), client: ctx.client };
}

export function adminRoutes(core: IdentityCore): Route[] {
  return [
    route(api.listUsers, ADMIN, (ctx) => pageOf(listUsers(core), ctx.query)),

    route(api.createUser, ADMIN, async (ctx) => {
      const { id, link } = await createUser(core, doer(ctx), ctx.body, ctx.origin);
      return { user: adminUserOf(core, id), link };
    }),

    route(api.setUserRole, ADMIN, (ctx) => {
      setUserRole(core, doer(ctx), ctx.params.userId, ctx.body.role);
      return adminUserOf(core, ctx.params.userId);
    }),

    route(api.endUserAccess, ADMIN, (ctx) => endUserAccess(core, doer(ctx), ctx.params.userId)),

    route(api.createPasswordResetLink, ADMIN, (ctx) => {
      const { link, expiresAt } = resetPasswordLink(core, doer(ctx), ctx.params.userId, ctx.origin);
      return { link, expiresAt };
    }),

    route(api.getInstanceSettings, ADMIN, () => instanceSettings(core)),

    route(api.updateInstanceSettings, ADMIN, (ctx) =>
      updateInstanceSettings(core, doer(ctx), ctx.body),
    ),

    route(api.listAllWorkspaces, ADMIN, (ctx) =>
      pageOf(listAllWorkspaces(core, ctx.actor()), ctx.query),
    ),

    route(api.claimWorkspace, ADMIN, (ctx) => claimWorkspace(core, doer(ctx), ctx.params.id)),

    route(api.listAuditEvents, ADMIN, (ctx) => {
      const { limit, cursor, ...filter } = ctx.query;
      return auditPage(core, filter, { limit, cursor });
    }),

    route(api.exportAuditEvents, ADMIN, (ctx) => {
      const day = new Date(core.now()).toISOString().slice(0, 10);
      return new FileReply(
        exportAudit(core, doer(ctx), ctx.query),
        `countersign-audit-${day}.csv`,
        'text/csv; charset=utf-8',
      );
    }),
  ];
}
