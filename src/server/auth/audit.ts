/**
 * Writing to the audit log (D16): who did it, by the name they have now, and
 * from where. The route layer gives each handler `audit()` with the person and
 * the request filled in; the account functions, which see the client
 * themselves, and the operator commands (no person, no address) call `audit`.
 */
import type { Db } from '../db';
import type { NewAuditEvent } from '../db/tables/audit-events';
import type { Client } from './core';

/** Who did something: a person, from a request; or the command line on the server. */
export interface Doer {
  userId: string | null;
  client: Client | null;
}

/** An operator command, run on the server. */
export const COMMAND_LINE: Doer = { userId: null, client: null };

/** An event, without who and where. */
export type AuditEntry = Omit<NewAuditEvent, 'actor' | 'address' | 'requestId'>;

/** Record `entry` as done by `by` (null: the command line on the server) from `client`. */
export function audit(db: Db, by: string | null, client: Client | null, entry: AuditEntry): void {
  const actor = by === null ? null : { id: by, name: db.users.get(by)?.name ?? by };
  db.audit.add({
    ...entry,
    actor,
    address: client?.address ?? null,
    requestId: client?.requestId ?? null,
  });
}

/** How an account is named in the log: its address, or its name when it has none. */
export function accountTarget(
  db: Db,
  userId: string,
): { type: 'account'; id: string; label: string } {
  const account = db.users.account(userId);
  return { type: 'account', id: userId, label: account?.email ?? account?.name ?? userId };
}
