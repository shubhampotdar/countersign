/**
 * Instance administration (D8, D16): people, the instance's settings, every
 * workspace, and the audit log. An administrator does these in the app, an
 * operator on the command line (cli.ts); both go through these functions, so
 * both are recorded alike, the command line with no person and no address.
 */
import type {
  AdminUser,
  AdminWorkspace,
  AuditEvent,
  InstanceSettings,
} from '../../shared/api/admin';
import type { InstanceRole } from '../../shared/api/identity';
import type { AuditEventRow, AuditQuery } from '../db/tables/audit-events';
import type { AccountRow } from '../db/tables/users';
import { HttpError } from '../errors';
import { createPasswordReset, endAccess, insertAccount, setInstanceRole } from './accounts';
import { accountTarget, audit, type Doer } from './audit';
import type { IdentityCore } from './core';

// ------------------------------------------------------------------ people

function adminUser(core: IdentityCore, account: AccountRow): AdminUser {
  const { db } = core;
  const { id, name, title, team, initials, color, email, role, createdAt } = account;
  return {
    id,
    name,
    title,
    team,
    initials,
    color,
    email,
    role,
    canSignIn: db.users.passwordHash(id) !== null,
    workspaces: db.members.countOf(id),
    createdAt,
  };
}

function accountOf(core: IdentityCore, userId: string): AccountRow {
  const row = core.db.users.account(userId);
  // the sample people of the demo are not accounts
  if (!row?.email) throw new HttpError('not_found', 'There is no account with this id.');
  return row;
}

/** Everyone with an account, by name. */
export function listUsers(core: IdentityCore): AdminUser[] {
  return core.db.users
    .all()
    .map((user) => core.db.users.account(user.id))
    .filter((row): row is AccountRow => Boolean(row?.email))
    .toSorted(
      (a, b) =>
        a.name.localeCompare(b.name, 'en', { sensitivity: 'base' }) || a.id.localeCompare(b.id),
    )
    .map((row) => adminUser(core, row));
}

export function adminUserOf(core: IdentityCore, userId: string): AdminUser {
  return adminUser(core, accountOf(core, userId));
}

/** An account without a password, and a link for its person to choose one. */
export function createUser(
  core: IdentityCore,
  doer: Doer,
  details: { name: string; email: string; role: InstanceRole },
  origin: string,
): { id: string; link: string } {
  // one write: the account, its place on the record and the link to choose a password
  return core.db.immediate(() => {
    const id = insertAccount(core, details, null);
    audit(core.db, doer.userId, doer.client, {
      action: 'account-created',
      target: accountTarget(core.db, id),
      detail: { role: details.role },
    });
    const { link } = resetLink(core, doer, id, origin);
    return { id, link };
  });
}

/**
 * A link for someone to choose a new password. Their sessions and API tokens
 * end now: whoever knows the old password, or holds a token made with it, is
 * out at once, not when the link is used.
 */
export function resetPasswordLink(
  core: IdentityCore,
  doer: Doer,
  userId: string,
  origin: string,
): { link: string; expiresAt: string; ended: { sessions: number; tokens: number } } {
  accountOf(core, userId);
  const ended = endUserAccess(core, doer, userId);
  return { ...resetLink(core, doer, userId, origin), ended };
}

function resetLink(
  core: IdentityCore,
  doer: Doer,
  userId: string,
  origin: string,
): { link: string; expiresAt: string } {
  const made = createPasswordReset(core, userId, origin);
  audit(core.db, doer.userId, doer.client, {
    action: 'password-reset-link',
    target: accountTarget(core.db, userId),
    detail: { expiresAt: made.expiresAt },
  });
  return made;
}

/** Sign someone out everywhere and revoke their API tokens. */
export function endUserAccess(
  core: IdentityCore,
  doer: Doer,
  userId: string,
): { sessions: number; tokens: number } {
  accountOf(core, userId);
  const ended = endAccess(core, userId);
  audit(core.db, doer.userId, doer.client, {
    action: 'access-ended',
    target: accountTarget(core.db, userId),
    detail: ended,
  });
  return ended;
}

/** The last administrator stays one (409). */
export function setUserRole(
  core: IdentityCore,
  doer: Doer,
  userId: string,
  role: InstanceRole,
): void {
  const before = accountOf(core, userId).role;
  setInstanceRole(core, userId, role);
  if (before !== role)
    audit(core.db, doer.userId, doer.client, {
      action: 'role-changed',
      target: accountTarget(core.db, userId),
      detail: { from: before, to: role },
    });
}

// ------------------------------------------------------------------ settings

export function instanceSettings(core: IdentityCore): InstanceSettings {
  return {
    workspaceCreation:
      core.db.instance.setting('workspace-creation') === 'admins' ? 'admins' : 'anyone',
  };
}

export function updateInstanceSettings(
  core: IdentityCore,
  doer: Doer,
  changes: Partial<InstanceSettings>,
): InstanceSettings {
  const before = instanceSettings(core);
  if (changes.workspaceCreation && changes.workspaceCreation !== before.workspaceCreation) {
    core.db.instance.setSetting('workspace-creation', changes.workspaceCreation);
    audit(core.db, doer.userId, doer.client, {
      action: 'instance-settings-changed',
      target: { type: 'instance', id: 'instance', label: 'This instance' },
      detail: { workspaceCreation: changes.workspaceCreation },
    });
  }
  return instanceSettings(core);
}

// ------------------------------------------------------------------ workspaces

/** Every workspace, by name, with its owners and the administrator's own role there. */
export function listAllWorkspaces(core: IdentityCore, adminId: string): AdminWorkspace[] {
  const { db } = core;
  return db.workspaces
    .all()
    .toSorted((a, b) => a.name.localeCompare(b.name, 'en', { sensitivity: 'base' }) || a.id - b.id)
    .map((w) => {
      const members = db.members.inWorkspace(w.id);
      return {
        id: w.id,
        name: w.name,
        createdAt: w.createdAt,
        owners: members
          .filter((m) => m.role === 'owner')
          .flatMap((m) => {
            const user = db.users.get(m.userId);
            return user ? [user] : [];
          }),
        members: members.length,
        yourRole: members.find((m) => m.userId === adminId)?.role ?? null,
      };
    });
}

// ------------------------------------------------------------------ the audit log

export function auditView(row: AuditEventRow): AuditEvent {
  return {
    id: row.id,
    at: row.at,
    actor: row.actorId === null ? null : { id: row.actorId, name: row.actorName ?? row.actorId },
    action: row.action,
    target:
      row.targetType === null
        ? null
        : { type: row.targetType, id: row.targetId ?? '', label: row.targetLabel ?? '' },
    workspaceId: row.workspaceId,
    address: row.address,
    requestId: row.requestId,
    detail: JSON.parse(row.detail) as AuditEvent['detail'],
  };
}

function badCursor(): HttpError {
  return new HttpError('invalid_request', 'cursor is not one this server gave out.', {
    fields: [{ path: 'cursor', message: 'is not one this server gave out' }],
  });
}

/** One page, newest first; the cursor is the id the next page starts below. */
export function auditPage(
  core: IdentityCore,
  filter: AuditQuery,
  page: { limit: number; cursor?: string },
): { items: AuditEvent[]; nextCursor: string | null } {
  let before: number | undefined;
  if (page.cursor !== undefined) {
    const text = Buffer.from(page.cursor, 'base64url').toString('utf8');
    if (!/^\d{1,15}$/.test(text)) throw badCursor();
    before = Number(text);
  }
  const rows = core.db.audit.newest(filter, page.limit + 1, before);
  const items = rows.slice(0, page.limit).map(auditView);
  const last = items.at(-1);
  return {
    items,
    nextCursor:
      rows.length > page.limit && last ? Buffer.from(String(last.id)).toString('base64url') : null,
  };
}

const CSV_COLUMNS = [
  'id',
  'at',
  'actor_id',
  'actor_name',
  'action',
  'target_type',
  'target_id',
  'target_label',
  'workspace_id',
  'address',
  'request_id',
  'detail',
] as const;

/**
 * One CSV field. Text a spreadsheet would read as a formula (a name such as
 * `=HYPERLINK(...)`) is prefixed with an apostrophe, so opening the export
 * cannot run it.
 */
export function csvField(value: string | number | null): string {
  if (value === null) return '';
  let text = String(value);
  if (typeof value === 'string' && /^[=+\-@\t\r]/.test(text)) text = `'${text}`;
  return /[",\r\n]/.test(text) ? `"${text.replaceAll('"', '""')}"` : text;
}

/** The events the filter picks, oldest first, as CSV. The export is itself recorded. */
export function exportAudit(core: IdentityCore, doer: Doer, filter: AuditQuery): Buffer {
  const lines = [CSV_COLUMNS.join(',')];
  let count = 0;
  for (const row of core.db.audit.oldest(filter)) {
    count++;
    lines.push(
      [
        row.id,
        row.at,
        row.actorId,
        row.actorName,
        row.action,
        row.targetType,
        row.targetId,
        row.targetLabel,
        row.workspaceId,
        row.address,
        row.requestId,
        row.detail,
      ]
        .map(csvField)
        .join(','),
    );
  }
  audit(core.db, doer.userId, doer.client, {
    action: 'audit-exported',
    detail: {
      events: count,
      action: filter.action ?? null,
      actor: filter.actor ?? null,
      workspace: filter.workspace ?? null,
      since: filter.since ?? null,
      until: filter.until ?? null,
    },
  });
  return Buffer.from(`${lines.join('\r\n')}\r\n`, 'utf8');
}
