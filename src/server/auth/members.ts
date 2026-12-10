/**
 * The members of a workspace (D8): listing them, changing a role, removing
 * someone, and an administrator making themself an owner. A workspace keeps
 * at least one owner; each check of that runs in the transaction that makes
 * the change, so two owners demoting each other at once leave one. Every
 * change is in the audit log (D16).
 */
import type { Member, WorkspaceRole } from '../../shared/api/members';
import type { Db } from '../db';
import type { MemberRow } from '../db/tables/members';
import { HttpError } from '../errors';
import { accountTarget, audit, type Doer } from './audit';
import { type IdentityCore, notInDemo } from './core';

export function memberView(db: Db, row: MemberRow): Member {
  const account = db.users.account(row.userId);
  if (!account) throw new Error(`member ${row.userId} has no row in users`);
  const { id, name, title, team, initials, color, email } = account;
  return {
    user: { id, name, title, team, initials, color, email },
    role: row.role,
    addedAt: row.createdAt,
  };
}

/** A workspace's members, owners first: `limit` from `offset`. */
export function listMembers(
  core: IdentityCore,
  workspaceId: number,
  offset: number,
  limit: number,
): Member[] {
  return core.db.members
    .inWorkspace(workspaceId, offset, limit)
    .map((row) => memberView(core.db, row));
}

function notAMember(): HttpError {
  return new HttpError('not_found', 'This person is not a member of this workspace.');
}

function onlyOwner(db: Db, userId: string): HttpError {
  const account = db.users.account(userId);
  return new HttpError(
    'conflict',
    `${account?.name ?? userId} is the only owner of this workspace. Make someone else an owner first.`,
  );
}

export function changeMemberRole(
  core: IdentityCore,
  doer: Doer,
  workspaceId: number,
  userId: string,
  role: WorkspaceRole,
): Member {
  notInDemo(core, 'Changes to members');
  const { db } = core;
  return db.immediate(() => {
    const current = db.members.get(workspaceId, userId);
    if (!current) throw notAMember();
    if (current.role === role) return memberView(db, current);
    if (current.role === 'owner' && db.members.countOwners(workspaceId) === 1)
      throw onlyOwner(db, userId);
    db.members.put(workspaceId, userId, role);
    // a viewer cannot review, so is no longer asked by default (D21)
    if (role === 'viewer') db.defaultReviewers.removeFromWorkspace(workspaceId, userId);
    audit(db, doer.userId, doer.client, {
      action: 'member-role-changed',
      target: accountTarget(db, userId),
      workspaceId,
      detail: { from: current.role, to: role },
    });
    const changed = db.members.get(workspaceId, userId);
    if (!changed) throw notAMember();
    return memberView(db, changed);
  });
}

/** Their drafts, change requests and reviews stay. */
export function removeMember(
  core: IdentityCore,
  doer: Doer,
  workspaceId: number,
  userId: string,
): void {
  notInDemo(core, 'Changes to members');
  const { db } = core;
  db.immediate(() => {
    const current = db.members.get(workspaceId, userId);
    if (!current) throw notAMember();
    if (current.role === 'owner' && db.members.countOwners(workspaceId) === 1)
      throw onlyOwner(db, userId);
    db.members.remove(workspaceId, userId);
    db.defaultReviewers.removeFromWorkspace(workspaceId, userId);
    audit(db, doer.userId, doer.client, {
      action: 'member-removed',
      target: accountTarget(db, userId),
      workspaceId,
      detail: { role: current.role },
    });
  });
}

/**
 * An instance administrator makes themself an owner of a workspace, for one
 * whose owners have left (D8). Always recorded, even when they were already a
 * member.
 */
export function claimWorkspace(
  core: IdentityCore,
  doer: Doer & { userId: string },
  workspaceId: number,
): Member {
  const { db } = core;
  return db.immediate(() => {
    const workspace = db.workspaces.get(workspaceId);
    if (!workspace) throw new HttpError('not_found', 'Workspace not found');
    const before = db.members.roleOf(workspaceId, doer.userId);
    if (before !== 'owner') db.members.put(workspaceId, doer.userId, 'owner');
    audit(db, doer.userId, doer.client, {
      action: 'workspace-claimed',
      target: { type: 'workspace', id: workspaceId, label: workspace.name },
      workspaceId,
      detail: { roleBefore: before },
    });
    const row = db.members.get(workspaceId, doer.userId);
    if (!row) throw notAMember();
    return memberView(db, row);
  });
}
