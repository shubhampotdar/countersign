/**
 * The members of a workspace, their roles, and what each role may do there
 * (D8). Owners manage members; people join through an invitation
 * (invitations.ts), and an instance administrator can make themself an owner
 * (admin.ts). A workspace always keeps at least one owner: removing or
 * demoting the last one is refused with 409. Someone who is not a member gets
 * 404 for everything in a workspace, as if it did not exist.
 */
import { z } from 'zod';
import { IdParam, Ok, PageQuery, Timestamp, UserId, page } from './common';
import { endpoint } from './endpoint';
import { User } from './records';

/** Owners run the workspace, editors change its files, reviewers review, viewers read. */
export const WorkspaceRole = z.enum(['owner', 'editor', 'reviewer', 'viewer']);
export type WorkspaceRole = z.infer<typeof WorkspaceRole>;

/**
 * What a member may do (D8); the server's policy (src/server/auth/policy.ts)
 * says which roles may do each.
 * - `read`: files, versions, diffs, change requests, evidence (every role)
 * - `comment`, `review`: comment; approve or request changes (reviewers and up)
 * - `contribute`: upload files, start drafts, add versions to your own draft,
 *   open, close and reopen your own change requests and set their reviewers
 *   (editors and owners)
 * - `merge`: merge when the rules are met (editors and owners, or owners only
 *   when the workspace says so)
 * - `manage`: what `contribute` allows on other people's drafts and change
 *   requests; lock and tag versions; choose key outputs (owners)
 * - `administer`: settings, review rules, members, invitations (owners)
 */
export const WorkspaceAction = z.enum([
  'read',
  'comment',
  'review',
  'contribute',
  'merge',
  'manage',
  'administer',
]);
export type WorkspaceAction = z.infer<typeof WorkspaceAction>;

/**
 * Your place in a workspace, sent with its pages so controls you cannot use
 * can be hidden: your role, and the actions it allows here. On a draft or a
 * change request page, `contribute` is there only when it is yours or you
 * may `manage`.
 */
export const WorkspaceAccess = z.object({
  role: WorkspaceRole,
  actions: z.array(WorkspaceAction),
  /**
   * For each action not in `actions`, why not: the server's own sentence, the
   * one its 403 would give, for the same workspace, draft or change request.
   * `reopen`, on a change request page: why it cannot be reopened now, when
   * its role allows it (another is open on its draft)
   */
  refusals: z.partialRecord(z.enum([...WorkspaceAction.options, 'reopen']), z.string()),
});
export type WorkspaceAccess = z.infer<typeof WorkspaceAccess>;

export const Member = z.object({
  /** `email` is null for a person without an account (a sample person) */
  user: User.extend({ email: z.string().nullable() }),
  role: WorkspaceRole,
  addedAt: Timestamp,
});
export type Member = z.infer<typeof Member>;

export const MemberPage = page(Member);

const MemberParams = z.object({ id: IdParam, userId: UserId });

/**
 * People who share a workspace with you, by name: for choosing reviewers
 * and writing mentions. `q` matches the start of any word of a name.
 */
export const listPeople = endpoint({
  method: 'GET',
  path: '/people',
  summary:
    'People who share a workspace with you, or the members of one, a page at a time, by name',
  access: 'user',
  query: PageQuery.extend({
    q: z.string().trim().max(100).optional(),
    /** only that workspace's current members (404 to someone who is not one) */
    workspace: IdParam.optional(),
    /** with `workspace`: only those whose role lets them review (and approve) */
    can: z.enum(['review']).optional(),
  }),
  response: page(User),
});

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
