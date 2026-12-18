/**
 * Who is responsible for an account or a workspace, for the engine's share (work/pool.ts): accounts
 * and workspaces one person makes count as that person's, so making more of them gets no more of
 * the engine. An account's root follows who invited whom up to an account an administrator made
 * or invited, or an administrator; a workspace an administrator created, or one made before this
 * was kept, is its own; one a member created is that member's root's.
 */
import type { Db } from '../db';

/** Links followed at most: an invitation chain longer than this is cut there. */
const CHAIN_MOST = 1000;

/** The account at the root of `userId`'s invitations: themselves, unless a member invited them. */
export function accountRoot(db: Db, userId: string): string {
  let at = userId;
  for (let i = 0; i < CHAIN_MOST; i++) {
    const inviter = db.users.maker(at)?.invitedBy ?? null;
    // an administrator's invitation, like an account an administrator makes, starts a root
    if (inviter === null || db.users.maker(inviter)?.role === 'admin') return at;
    at = inviter;
  }
  return at;
}

/** The engine's group for work in a workspace: its own (`w:`), or its creator's root's (`r:`). */
export function workspaceGroup(db: Db, workspaceId: number): string {
  const creator = db.workspaces.createdBy(workspaceId);
  if (creator === null || db.users.maker(creator)?.role === 'admin') return `w:${workspaceId}`;
  return `r:${accountRoot(db, creator)}`;
}
