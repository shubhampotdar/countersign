/**
 * Instance administration (D8, D16), for people whose instance role is
 * `admin`: the people of the instance, its settings, every workspace (to make
 * yourself an owner of one, which is audited), and the audit log. Every
 * endpoint needs a signed-in browser (D7), and the demo has none of them.
 */
import { z } from 'zod';
import { Email, Id, IdParam, PageQuery, PersonName, Timestamp, UserId, page } from './common';
import { endpoint } from './endpoint';
import { InstanceRole } from './identity';
import { Member, WorkspaceRole } from './members';
import { User } from './records';

// ------------------------------------------------------------------ the audit log

/**
 * What the audit log records (D16). It is append-only and apart from the
 * activity people see on a file.
 */
export const AuditAction = z.enum([
  /** the first administrator, at setup */
  'setup',
  'sign-in',
  /** a wrong password, or an address without an account (then without a target) */
  'sign-in-failed',
  /** made by an administrator, the command line, or by accepting an invitation */
  'account-created',
  /** an instance role: admin or member */
  'role-changed',
  'password-changed',
  /** a reset link made by an administrator or the command line */
  'password-reset-link',
  /** a new password set from a reset link; it ends the person's sessions and tokens */
  'password-reset',
  /** every session and API token of a person ended by an administrator or the command line */
  'access-ended',
  'token-created',
  'token-revoked',
  'invitation-created',
  'invitation-revoked',
  'invitation-accepted',
  'workspace-created',
  /** settings and review rules */
  'workspace-settings-changed',
  'member-role-changed',
  'member-removed',
  /** an administrator made themself an owner of a workspace */
  'workspace-claimed',
  'merged',
  /** a merge someone asked for was refused: its reason code, the kinds of what stopped it, how many */
  'merge-refused',
  /** an upgrade closed the older of two open change requests on one draft (migration 10) */
  'request-closed-by-upgrade',
  'version-locked',
  'instance-settings-changed',
  'audit-exported',
  'webhook-created',
  /** its address, events, description or whether it is active */
  'webhook-changed',
  'webhook-deleted',
  'webhook-secret-replaced',
  /** turned off by the server after a long run of failed deliveries */
  'webhook-disabled',
  /** events dropped because too many deliveries were waiting: one entry per run of drops */
  'webhook-deliveries-dropped',
]);
export type AuditAction = z.infer<typeof AuditAction>;

export const AuditTargetType = z.enum([
  'account',
  'workspace',
  'invitation',
  'token',
  'change-request',
  'version',
  'instance',
  'webhook',
]);
export type AuditTargetType = z.infer<typeof AuditTargetType>;

/** One value of an event's particulars. */
const DetailValue = z.union([z.string(), z.number(), z.boolean(), z.null()]);

export const AuditEvent = z.object({
  id: Id,
  at: Timestamp,
  /** who did it, by the name they had then; null for the command line on the server */
  actor: z.object({ id: UserId, name: z.string() }).nullable(),
  action: AuditAction,
  /** what it was done to, named as it was then; null when there is nothing to name */
  target: z.object({ type: AuditTargetType, id: z.string(), label: z.string() }).nullable(),
  workspaceId: Id.nullable(),
  /** the client's network address; null for the command line */
  address: z.string().nullable(),
  /** the request's id, as in the server log; null for the command line */
  requestId: z.string().nullable(),
  /** the particulars: the role given, the settings changed, the version made */
  detail: z.record(z.string(), DetailValue),
});
export type AuditEvent = z.infer<typeof AuditEvent>;

/** Narrow the log; every filter is optional. */
export const AuditFilter = z.object({
  action: AuditAction.optional(),
  /** events by this person */
  actor: UserId.optional(),
  /** events in this workspace */
  workspace: IdParam.optional(),
  /** at or after this instant */
  since: Timestamp.optional(),
  /** before this instant */
  until: Timestamp.optional(),
});
export type AuditFilter = z.infer<typeof AuditFilter>;

/** Newest first. */
export const listAuditEvents = endpoint({
  method: 'GET',
  path: '/admin/audit',
  summary: 'The audit log, newest first',
  access: 'session',
  query: PageQuery.extend(AuditFilter.shape),
  response: page(AuditEvent),
});

/**
 * The same events as CSV, oldest first, one row per event (`detail` as JSON
 * in its own column). Exporting is itself recorded.
 */
export const exportAuditEvents = endpoint({
  method: 'GET',
  path: '/admin/audit/export',
  summary: 'Download the audit log as CSV',
  access: 'session',
  query: AuditFilter,
  response: 'file',
});

// ------------------------------------------------------------------ people

export const AdminUser = User.extend({
  email: z.string().nullable(),
  role: InstanceRole,
  /** has a password; false until an invitation or reset link is used */
  canSignIn: z.boolean(),
  /** how many workspaces they are a member of */
  workspaces: z.number().int().min(0),
  createdAt: Timestamp,
});
export type AdminUser = z.infer<typeof AdminUser>;

/** By name. */
export const listUsers = endpoint({
  method: 'GET',
  path: '/admin/users',
  summary: 'Everyone with an account on this instance',
  access: 'session',
  query: PageQuery,
  response: page(AdminUser),
});

const UserParams = z.object({ userId: UserId });

/** Without email, the link is for the administrator to pass on; it works once, for 24 hours. */
export const createUser = endpoint({
  method: 'POST',
  path: '/admin/users',
  summary: 'Make an account, with a link to choose its password',
  access: 'session',
  body: z.strictObject({ email: Email, name: PersonName, role: InstanceRole.default('member') }),
  response: z.object({ user: AdminUser, link: z.string() }),
});

/** The last administrator stays one: making them a member is refused with 409. */
export const setUserRole = endpoint({
  method: 'PATCH',
  path: '/admin/users/:userId',
  summary: "Change someone's instance role",
  access: 'session',
  params: UserParams,
  body: z.strictObject({ role: InstanceRole }),
  response: AdminUser,
});

/** Signs them out everywhere, and revokes their API tokens. */
export const endUserAccess = endpoint({
  method: 'POST',
  path: '/admin/users/:userId/end-access',
  summary: "End someone's sessions and API tokens",
  access: 'session',
  params: UserParams,
  response: z.object({ sessions: z.number().int().min(0), tokens: z.number().int().min(0) }),
});

/**
 * Ends their sessions and API tokens at once, as `countersign user reset-password` does: whoever
 * needs the link may be taking the account back.
 */
export const createPasswordResetLink = endpoint({
  method: 'POST',
  path: '/admin/users/:userId/password-reset',
  summary: 'A link for someone to choose a new password',
  access: 'session',
  params: UserParams,
  response: z.object({ link: z.string(), expiresAt: Timestamp }),
});

// ------------------------------------------------------------------ settings

export const InstanceSettings = z.object({
  /** who may create a workspace: anyone signed in, or administrators only */
  workspaceCreation: z.enum(['anyone', 'admins']),
});
export type InstanceSettings = z.infer<typeof InstanceSettings>;

export const getInstanceSettings = endpoint({
  method: 'GET',
  path: '/admin/settings',
  summary: "This instance's settings",
  access: 'session',
  response: InstanceSettings,
});

/** Fields left out keep their value. */
export const updateInstanceSettings = endpoint({
  method: 'PATCH',
  path: '/admin/settings',
  summary: "Change this instance's settings",
  access: 'session',
  body: z.strictObject({ workspaceCreation: InstanceSettings.shape.workspaceCreation.optional() }),
  response: InstanceSettings,
});

// ------------------------------------------------------------------ workspaces

/** Enough to choose one; its contents stay closed until you are a member. */
export const AdminWorkspace = z.object({
  id: Id,
  name: z.string(),
  createdAt: Timestamp,
  owners: z.array(User),
  members: z.number().int().min(0),
  /** your role there; null when you are not a member */
  yourRole: WorkspaceRole.nullable(),
});
export type AdminWorkspace = z.infer<typeof AdminWorkspace>;

/** By name. */
export const listAllWorkspaces = endpoint({
  method: 'GET',
  path: '/admin/workspaces',
  summary: 'Every workspace on this instance, and who owns it',
  access: 'session',
  query: PageQuery,
  response: page(AdminWorkspace),
});

/** For a workspace whose owners have left. It is recorded in the audit log. */
export const claimWorkspace = endpoint({
  method: 'POST',
  path: '/admin/workspaces/:id/claim',
  summary: 'Make yourself an owner of a workspace',
  access: 'session',
  params: z.object({ id: IdParam }),
  response: Member,
});
