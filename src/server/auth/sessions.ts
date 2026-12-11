/**
 * Sessions (D5): an opaque 256-bit token in a cookie; the database keeps its
 * SHA-256. A session ends when unused for the idle timeout or at its absolute
 * end, whichever comes first, when its person signs out, or when their
 * password changes.
 */
import type { Session } from '../../shared/api/sessions';
import type { SessionRow } from '../db/tables/sessions';
import type { UserRow } from '../db/tables/users';
import type { Client, IdentityCore } from './core';
import { hashSecret, newSecret } from './secrets';

/** Recording every request's time would be a write per request; once a minute is enough. */
const TOUCH_EVERY_MS = 60_000;

export interface ActiveSession {
  session: SessionRow;
  user: UserRow;
}

export function expiresAt(core: IdentityCore, row: SessionRow): number {
  const { sessionIdleMs, sessionMaxMs } = core.settings;
  return Math.min(
    Date.parse(row.lastSeenAt) + sessionIdleMs,
    Date.parse(row.createdAt) + sessionMaxMs,
  );
}

/** A new session for `userId`; the token goes in the cookie and nowhere else. */
export function startSession(
  core: IdentityCore,
  userId: string,
  client: Client,
): { token: string; id: number } {
  const token = newSecret();
  const id = core.db.sessions.insert({ userId, tokenHash: hashSecret(token), ...client });
  return { token, id };
}

/**
 * The live session a cookie names, or null; an expired one is deleted on the
 * way. Reading it writes nothing: `sessionSeen` marks it used, once the
 * request is let through (a refused request is no sign of use).
 */
export function resumeSession(core: IdentityCore, token: string): ActiveSession | null {
  const { db } = core;
  const session = db.sessions.byTokenHash(hashSecret(token));
  if (!session) return null;
  const now = core.now();
  if (now >= expiresAt(core, session)) {
    db.sessions.delete(session.id, session.userId);
    return null;
  }
  const user = db.users.get(session.userId);
  if (!user) return null;
  return { session, user };
}

/** Mark a session used by this client: when it moved, or not for a while. */
export function sessionSeen(core: IdentityCore, session: SessionRow, client: Client): void {
  const moved = client.address !== session.address || client.device !== session.device;
  if (moved || core.now() - Date.parse(session.lastSeenAt) >= TOUCH_EVERY_MS)
    core.db.sessions.touch(session.id, client);
}

export function listSessions(
  core: IdentityCore,
  userId: string,
  current: number | null,
): Session[] {
  return core.db.sessions.ofUser(userId).map((row) => ({
    id: row.id,
    current: row.id === current,
    createdAt: row.createdAt,
    lastSeenAt: row.lastSeenAt,
    expiresAt: new Date(expiresAt(core, row)).toISOString(),
    device: row.device,
    address: row.address,
  }));
}

/** Sessions past their end, deleted now and then rather than left until someone presents one. */
export function sweepSessions(core: IdentityCore): number {
  const now = core.now();
  const idleBefore = new Date(now - core.settings.sessionIdleMs).toISOString();
  const startedBefore = new Date(now - core.settings.sessionMaxMs).toISOString();
  return core.db.sessions.deleteExpired(idleBefore, startedBefore);
}
