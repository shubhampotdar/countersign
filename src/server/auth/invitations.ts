/**
 * Invitations: how people join a workspace, and how accounts are made after
 * the first. The link carries a token (after `#`, so it never reaches a
 * server log); accepting it creates the account, or adds the signed-in
 * person, and is possible once, within seven days.
 */
import type {
  AcceptInvitationBody,
  CreateInvitationBody,
  Invitation,
  InvitationCreated,
  InvitationLookup,
} from '../../shared/api/invitations';
import { invitationLink } from '../../shared/api/links';
import type { WorkspaceRole } from '../../shared/api/members';
import type { InvitationRow } from '../db/tables/invitations';
import { HttpError } from '../errors';
import { insertAccount } from './accounts';
import { accountTarget, audit } from './audit';
import { type Client, type IdentityCore, isoIn, notInDemo } from './core';
import { WORKSPACE_ACTIONS } from './policy';
import { addressKey } from './rate-limit';
import { queueEmail } from '../mail/outbox';
import { settle } from '../work/request-context';
import { hashSecret, newSecret } from './secrets';

export const INVITATION_LIFETIME_MS = 7 * 24 * 60 * 60 * 1000;

function view(core: IdentityCore, row: InvitationRow): Invitation {
  const { id, workspaceId, email, role, invitedBy, createdAt, expiresAt } = row;
  const status = Date.parse(expiresAt) <= core.now() ? 'expired' : 'pending';
  return { id, workspaceId, email, role, invitedBy, createdAt, expiresAt, status };
}

function workspaceOf(core: IdentityCore, id: number): { id: number; name: string } {
  const workspace = core.db.workspaces.get(id);
  if (!workspace) throw new HttpError('not_found', 'Workspace not found');
  return workspace;
}

/** A workspace's invitations, newest first: `limit` from `offset`. */
export function listInvitations(
  core: IdentityCore,
  workspaceId: number,
  offset: number,
  limit: number,
): Invitation[] {
  workspaceOf(core, workspaceId);
  return core.db.invitations.ofWorkspace(workspaceId, offset, limit).map((row) => view(core, row));
}

/** Without email the link is returned, once, for the inviter to pass on. */
export function createInvitation(
  core: IdentityCore,
  inviter: string,
  workspaceId: number,
  body: CreateInvitationBody,
  origin: string,
): InvitationCreated {
  notInDemo(core, 'Invitations');
  core.limits.invite.take(inviter);
  workspaceOf(core, workspaceId);
  const invitee = core.db.users.byEmail(body.email);
  if (invitee && core.db.members.get(workspaceId, invitee.id))
    throw new HttpError('conflict', `${body.email} is already a member of this workspace.`, {
      reason: 'already_exists',
    });
  const token = newSecret();
  const id = core.db.invitations.replace({
    workspaceId,
    email: body.email,
    role: body.role,
    tokenHash: hashSecret(token),
    invitedBy: inviter,
    expiresAt: isoIn(core, INVITATION_LIFETIME_MS),
  });
  const row = core.db.invitations.get(id);
  if (!row) throw new Error(`Invitation ${id} was not stored`);
  const link = invitationLink(origin, token);
  if (!core.settings.email) return { invitation: view(core, row), link };
  const workspace = workspaceOf(core, workspaceId);
  const by = core.db.users.get(inviter)?.name ?? 'Someone';
  queueEmail(core.db, {
    to: body.email,
    subject: `${by} invited you to ${workspace.name}`,
    text: `${by} invited you to the workspace “${workspace.name}” as ${body.role === 'owner' ? 'an' : 'a'} ${body.role}.\n\nAccept the invitation:\n${link}\n\nThe link works once, until ${row.expiresAt.slice(0, 10)}. If you did not expect it, ignore this email.`,
  });
  // sent by email: nobody else sees the link
  return { invitation: view(core, row), link: null };
}

export function revokeInvitation(core: IdentityCore, id: number): void {
  if (!core.db.invitations.get(id)) throw new HttpError('not_found', 'Invitation not found');
  core.db.invitations.delete(id);
}

/** Whether `a` can do more than `b`: owner, editor, reviewer, viewer. */
function outranks(a: WorkspaceRole, b: WorkspaceRole): boolean {
  return WORKSPACE_ACTIONS.read.indexOf(a) < WORKSPACE_ACTIONS.read.indexOf(b);
}

/** The invitation a token names, if it can still be accepted; 404 otherwise. */
function findInvitation(core: IdentityCore, token: string, client: Client): InvitationRow {
  notInDemo(core, 'Invitations');
  core.limits.invitationLinks.take(addressKey(client.address));
  const row = core.db.invitations.byTokenHash(hashSecret(token));
  if (!row || Date.parse(row.expiresAt) <= core.now())
    throw new HttpError(
      'not_found',
      'This invitation link does not work: it was used, withdrawn, or it has expired. Ask for a new one.',
    );
  return row;
}

export function lookUpInvitation(
  core: IdentityCore,
  token: string,
  client: Client,
): InvitationLookup {
  const row = findInvitation(core, token, client);
  const inviter = core.db.users.get(row.invitedBy);
  return {
    workspace: { id: row.workspaceId, name: workspaceOf(core, row.workspaceId).name },
    email: row.email,
    role: row.role,
    invitedBy: { name: inviter?.name ?? '' },
    expiresAt: row.expiresAt,
    accountExists: core.db.users.byEmail(row.email) !== undefined,
  };
}

/**
 * Accept: an address with an account must be signed in as it; one without
 * gets an account from `name` and `password`. Returns who joined, and where.
 */
export async function acceptInvitation(
  core: IdentityCore,
  body: AcceptInvitationBody,
  signedIn: string | null,
  client: Client,
): Promise<{ userId: string; workspaceId: number; created: boolean }> {
  const row = findInvitation(core, body.token, client);
  const account = core.db.users.byEmail(row.email);
  if (account) {
    if (signedIn === null)
      throw new HttpError('unauthenticated', `Sign in as ${row.email} to accept this invitation.`);
    if (signedIn !== account.id)
      throw new HttpError(
        'forbidden',
        `This invitation is for ${row.email}. Sign in with that address to accept it.`,
      );
  } else {
    const missing = (['name', 'password'] as const).filter((field) => body[field] === undefined);
    if (missing.length)
      throw new HttpError(
        'invalid_request',
        'Choose your name and a password to create your account.',
        {
          fields: missing.map((path) => ({ path, message: 'is required' })),
        },
      );
  }
  const passwordHash =
    !account && body.password !== undefined ? await core.passwords.hash(body.password) : null;
  // read again under the write lock: of several people accepting at once, one joins and the
  // others are told it was just used
  return core.db.immediate(() => {
    const current = core.db.invitations.get(row.id);
    if (current?.tokenHash !== row.tokenHash)
      throw new HttpError(
        'conflict',
        'This invitation was accepted or withdrawn a moment ago. Ask for a new one if you still need it.',
      );
    const userId =
      account?.id ??
      insertAccount(
        core,
        { name: body.name ?? '', email: row.email, role: 'member' },
        passwordHash,
        row.invitedBy,
      );
    // someone who joined another way since keeps the higher of the two roles
    const before = core.db.members.roleOf(row.workspaceId, userId);
    const role = before && outranks(before, row.role) ? before : row.role;
    core.db.members.put(row.workspaceId, userId, role);
    core.db.invitations.delete(row.id);
    if (!account)
      audit(core.db, userId, client, {
        action: 'account-created',
        target: accountTarget(core.db, userId),
        detail: { role: 'member', invitation: row.id },
      });
    audit(core.db, userId, client, {
      action: 'invitation-accepted',
      target: { type: 'invitation', id: row.id, label: row.email },
      workspaceId: row.workspaceId,
      detail: { role, invitedAs: row.role, invitedBy: row.invitedBy },
    });
    const accepted = { userId, workspaceId: row.workspaceId, created: !account };
    // the session and the answer go with it (api/invitations.ts)
    settle(accepted);
    return accepted;
  });
}
