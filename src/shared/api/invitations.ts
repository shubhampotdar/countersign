/**
 * Invitations: how people join a workspace, and how accounts are made after
 * the first. An owner invites an email address with a role; the link that
 * is emailed (or shown to the owner, when the instance has no email) carries
 * a token. Accepting it either creates the account (name and password) or,
 * when the address already has one, adds the signed-in person to the
 * workspace. An invitation is used once and expires after seven days.
 */
import { z } from 'zod';
import {
  Email,
  Id,
  IdParam,
  Ok,
  PageQuery,
  Password,
  PersonName,
  Timestamp,
  UserId,
  page,
} from './common';
import { endpoint } from './endpoint';
import { Me } from './identity';
import { WorkspaceRole } from './members';
import { withPeople } from './records';

export const InvitationStatus = z.enum(['pending', 'expired']);

export const Invitation = z.object({
  id: Id,
  workspaceId: Id,
  email: z.string(),
  role: WorkspaceRole,
  invitedBy: UserId,
  createdAt: Timestamp,
  expiresAt: Timestamp,
  status: InvitationStatus,
});
export type Invitation = z.infer<typeof Invitation>;

export const InvitationPage = page(Invitation);

export const CreateInvitationBody = z.strictObject({ email: Email, role: WorkspaceRole });
export type CreateInvitationBody = z.infer<typeof CreateInvitationBody>;

export const InvitationCreated = z.object({
  invitation: Invitation,
  /**
   * The link to pass on, when the instance cannot send email; null when it
   * was emailed. It is shown only here, once.
   */
  link: z.string().nullable(),
});
export type InvitationCreated = z.infer<typeof InvitationCreated>;

/** The token from an invitation link. */
export const InvitationToken = z.string().min(1).max(200);

/** What an invitation link offers, shown before it is accepted. */
export const InvitationLookup = z.object({
  workspace: z.object({ id: Id, name: z.string() }),
  email: z.string(),
  role: WorkspaceRole,
  invitedBy: z.object({ name: z.string() }),
  expiresAt: Timestamp,
  /** the address has an account: sign in as it to accept, instead of choosing a password */
  accountExists: z.boolean(),
});
export type InvitationLookup = z.infer<typeof InvitationLookup>;

/**
 * `name` and `password` create the account and are required when the
 * address has none. When it has one, the caller must be signed in as that
 * account, and they are ignored.
 */
export const AcceptInvitationBody = z.strictObject({
  token: InvitationToken,
  name: PersonName.optional(),
  password: Password.optional(),
});
export type AcceptInvitationBody = z.infer<typeof AcceptInvitationBody>;

export const InvitationAccepted = z.object({ me: Me, workspaceId: Id });
export type InvitationAccepted = z.infer<typeof InvitationAccepted>;

/** Pending and expired invitations, newest first. Accepted and revoked ones are not listed. */
export const listInvitations = endpoint({
  method: 'GET',
  path: '/workspaces/:id/invitations',
  summary: "A workspace's open invitations",
  access: 'session',
  params: z.object({ id: IdParam }),
  query: PageQuery,
  response: withPeople(InvitationPage),
});

/** Inviting an address again replaces its earlier invitation to the workspace. */
export const createInvitation = endpoint({
  method: 'POST',
  path: '/workspaces/:id/invitations',
  summary: 'Invite someone to a workspace',
  access: 'session',
  params: z.object({ id: IdParam }),
  body: CreateInvitationBody,
  response: InvitationCreated,
});

export const revokeInvitation = endpoint({
  method: 'DELETE',
  path: '/invitations/:id',
  summary: 'Withdraw an invitation',
  access: 'session',
  params: z.object({ id: IdParam }),
  response: Ok,
});

/** 404 when the token is unknown, used, withdrawn or expired. */
export const lookUpInvitation = endpoint({
  method: 'POST',
  path: '/invitations/lookup',
  summary: 'What an invitation link offers',
  access: 'public',
  body: z.strictObject({ token: InvitationToken }),
  response: InvitationLookup,
});

export const acceptInvitation = endpoint({
  method: 'POST',
  path: '/invitations/accept',
  summary: 'Accept an invitation, creating the account if needed, and sign in',
  access: 'public',
  body: AcceptInvitationBody,
  response: InvitationAccepted,
});
