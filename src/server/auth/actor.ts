/** The person asking, as the policy (policy.ts) sees them. */
import type { Db } from '../db';
import type { Actor } from './policy';

export function actorOf(db: Db, userId: string): Actor {
  return {
    id: userId,
    role: db.users.account(userId)?.role ?? 'member',
    roleIn: (workspaceId) => db.members.roleOf(workspaceId, userId),
  };
}
