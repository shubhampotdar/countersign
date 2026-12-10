/**
 * The audit log (D16): security-relevant actions, append-only. Migration 4
 * makes the table refuse UPDATE and DELETE; this module only adds and reads.
 */
import type { AuditAction, AuditFilter, AuditTargetType } from '../../../shared/api/admin';
import type { Connection, SqlValue } from '../connection';
import { timestamp } from '../time';

export interface AuditEventRow {
  id: number;
  at: string;
  actorId: string | null;
  actorName: string | null;
  action: AuditAction;
  targetType: AuditTargetType | null;
  targetId: string | null;
  targetLabel: string | null;
  workspaceId: number | null;
  address: string | null;
  requestId: string | null;
  /** JSON: an object of strings, numbers, booleans and nulls */
  detail: string;
}

export interface NewAuditEvent {
  actor: { id: string; name: string } | null;
  action: AuditAction;
  target?: { type: AuditTargetType; id: string | number; label: string } | null;
  workspaceId?: number | null;
  address?: string | null;
  requestId?: string | null;
  detail?: Record<string, string | number | boolean | null>;
}

/** AuditFilter, as the server reads it: the workspace is a number. */
export type AuditQuery = Omit<AuditFilter, 'workspace'> & { workspace?: number };

/** Each filter given, as a condition on a column (times as stored, in UTC). */
function where(filter: AuditQuery): { clause: string; params: SqlValue[] } {
  const terms: Array<[string, SqlValue | undefined]> = [
    ['action = ?', filter.action],
    ['actor_id = ?', filter.actor],
    ['workspace_id = ?', filter.workspace],
    ['at >= ?', filter.since && new Date(filter.since).toISOString()],
    ['at < ?', filter.until && new Date(filter.until).toISOString()],
  ];
  const given = terms.filter((term): term is [string, SqlValue] => term[1] !== undefined);
  return {
    clause: given.length ? `WHERE ${given.map(([term]) => term).join(' AND ')}` : '',
    params: given.map(([, value]) => value),
  };
}

export class AuditEvents {
  constructor(private readonly sql: Connection) {}

  add(event: NewAuditEvent): number {
    return this.sql.run(
      `INSERT INTO audit_events (at, actor_id, actor_name, action, target_type, target_id, target_label,
         workspace_id, address, request_id, detail) VALUES (?,?,?,?,?,?,?,?,?,?,?)`,
      timestamp(),
      event.actor?.id ?? null,
      event.actor?.name ?? null,
      event.action,
      event.target?.type ?? null,
      event.target ? String(event.target.id) : null,
      event.target?.label ?? null,
      event.workspaceId ?? null,
      event.address ?? null,
      event.requestId ?? null,
      JSON.stringify(event.detail ?? {}),
    ).id;
  }

  /** Newest first: up to `limit` events with an id below `before`, when given. */
  newest(filter: AuditQuery, limit: number, before?: number): AuditEventRow[] {
    const { clause, params } = where(filter);
    const below = before === undefined ? '' : `${clause ? ' AND' : 'WHERE'} id < ?`;
    return this.sql.all<AuditEventRow>(
      `SELECT * FROM audit_events ${clause}${below} ORDER BY id DESC LIMIT ?`,
      ...params,
      ...(before === undefined ? [] : [before]),
      limit,
    );
  }

  /** Oldest first, a batch at a time, for the export. */
  *oldest(filter: AuditQuery, batch = 1000): Generator<AuditEventRow> {
    const { clause, params } = where(filter);
    let after = 0;
    for (;;) {
      const rows = this.sql.all<AuditEventRow>(
        `SELECT * FROM audit_events ${clause}${clause ? ' AND' : 'WHERE'} id > ? ORDER BY id LIMIT ?`,
        ...params,
        after,
        batch,
      );
      yield* rows;
      if (rows.length < batch) return;
      after = rows[rows.length - 1].id;
    }
  }
}
