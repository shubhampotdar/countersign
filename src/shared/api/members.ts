/**
 * The members of a workspace and their roles. Owners manage them; people
 * join through an invitation (invitations.ts). A workspace always keeps at
 * least one owner: removing or demoting the last one is refused with 409.
 */
import { z } from 'zod';
import { IdParam, Ok, PageQuery, Timestamp, UserId, page } from './common';
import { endpoint } from './endpoint';
import { User } from './records';

/** Owners run the workspace, editors change its files, reviewers review, viewers read. */
export const WorkspaceRole = z.enum(['owner', 'editor', 'reviewer', 'viewer']);
export type WorkspaceRole = z.infer<typeof WorkspaceRole>;

export const Member = z.object({
  /** `email` is null for a person without an account (a sample person) */
  user: User.extend({ email: z.string().nullable() }),
  role: WorkspaceRole,
  addedAt: Timestamp,
});
export type Member = z.infer<typeof Member>;

export const MemberPage = page(Member);

const MemberParams = z.object({ id: IdParam, userId: UserId });

/** Members in the order owners, editors, reviewers, viewers, then by name. */
export const listMembers = endpoint({
  method: 'GET',
  path: '/workspaces/:id/members',
  summary: "A workspace's members and their roles",
  access: 'user',
  params: z.object({ id: IdParam }),
  query: PageQuery,
  response: MemberPage,
});

export const changeMemberRole = endpoint({
  method: 'PATCH',
  path: '/workspaces/:id/members/:userId',
  summary: "Change a member's role",
  access: 'session',
  params: MemberParams,
  body: z.strictObject({ role: WorkspaceRole }),
  response: Member,
});

/** Their drafts, change requests and reviews stay; they lose access to the workspace. */
export const removeMember = endpoint({
  method: 'DELETE',
  path: '/workspaces/:id/members/:userId',
  summary: 'Remove a member from a workspace',
  access: 'session',
  params: MemberParams,
  response: Ok,
});
