/** Webhooks (D19) and their deliveries: a queue kept in the database, with a log. */
import type { Connection } from '../connection';
import { FlagReader } from '../flags';
import { timestamp } from '../time';

export interface WebhookRow {
  id: number;
  workspaceId: number;
  url: string;
  description: string;
  /** JSON WebhookEvent[] */
  events: string;
  active: boolean;
  /** encrypted with the instance's key */
  secret: string;
  createdBy: string;
  createdAt: string;
}

export interface DeliveryRow {
  id: number;
  webhookId: number;
  event: string;
  payload: string;
  status: 'pending' | 'delivered' | 'failed';
  attempts: number;
  responseStatus: number | null;
  error: string | null;
  durationMs: number | null;
  createdAt: string;
  lastAttemptAt: string | null;
  nextAttemptAt: string | null;
  redeliveryOf: number | null;
}

export class Webhooks {
  private readonly rows: FlagReader<WebhookRow, 'active'>;

  constructor(private readonly sql: Connection) {
    this.rows = new FlagReader(sql, ['active']);
  }

  get(id: number): WebhookRow | undefined {
    return this.rows.get('SELECT * FROM webhooks WHERE id = ?', id);
  }

  ofWorkspace(workspaceId: number): WebhookRow[] {
    return this.rows.all('SELECT * FROM webhooks WHERE workspace_id = ? ORDER BY id', workspaceId);
  }

  count(workspaceId: number): number {
    return this.sql.scalar(
      'SELECT COUNT(*) AS n FROM webhooks WHERE workspace_id = ?',
      workspaceId,
    );
  }

  insert(w: Omit<WebhookRow, 'id' | 'createdAt'>): number {
    return this.sql.run(
      `INSERT INTO webhooks (workspace_id, url, description, events, active, secret, created_by, created_at)
       VALUES (?,?,?,?,?,?,?,?)`,
      w.workspaceId,
      w.url,
      w.description,
      w.events,
      w.active ? 1 : 0,
      w.secret,
      w.createdBy,
      timestamp(),
    ).id;
  }

  update(id: number, w: Pick<WebhookRow, 'url' | 'description' | 'events' | 'active'>): void {
    this.sql.run(
      'UPDATE webhooks SET url = ?, description = ?, events = ?, active = ? WHERE id = ?',
      w.url,
      w.description,
      w.events,
      w.active ? 1 : 0,
      id,
    );
  }

  setSecret(id: number, secret: string): void {
    this.sql.run('UPDATE webhooks SET secret = ? WHERE id = ?', secret, id);
  }

  /** Its deliveries go with it (ON DELETE CASCADE). */
  delete(id: number): void {
    this.sql.run('DELETE FROM webhooks WHERE id = ?', id);
  }
}

export class WebhookDeliveries {
  constructor(private readonly sql: Connection) {}

  get(id: number): DeliveryRow | undefined {
    return this.sql.get<DeliveryRow>('SELECT * FROM webhook_deliveries WHERE id = ?', id);
  }

  /** Queue a delivery to be tried now; `payload` is filled in by `setPayload` once the id is known. */
  queue(d: { webhookId: number; event: string; redeliveryOf?: number | null }): number {
    const now = timestamp();
    return this.sql.run(
      `INSERT INTO webhook_deliveries (webhook_id, event, payload, created_at, next_attempt_at, redelivery_of)
       VALUES (?,?, '', ?,?,?)`,
      d.webhookId,
      d.event,
      now,
      now,
      d.redeliveryOf ?? null,
    ).id;
  }

  setPayload(id: number, payload: string): void {
    this.sql.run('UPDATE webhook_deliveries SET payload = ? WHERE id = ?', payload, id);
  }

  /** A page of a webhook's deliveries, newest first: `limit` below `below`. */
  page(webhookId: number, below: number, limit: number): DeliveryRow[] {
    return this.sql.all<DeliveryRow>(
      'SELECT * FROM webhook_deliveries WHERE webhook_id = ? AND id < ? ORDER BY id DESC LIMIT ?',
      webhookId,
      below,
      limit,
    );
  }

  latest(webhookId: number): DeliveryRow | undefined {
    return this.sql.get<DeliveryRow>(
      'SELECT * FROM webhook_deliveries WHERE webhook_id = ? ORDER BY id DESC LIMIT 1',
      webhookId,
    );
  }

  /** Pending deliveries whose time has come, oldest first. */
  due(now: string, limit: number): DeliveryRow[] {
    return this.sql.all<DeliveryRow>(
      `SELECT * FROM webhook_deliveries WHERE status = 'pending' AND next_attempt_at <= ?
       ORDER BY next_attempt_at LIMIT ?`,
      now,
      limit,
    );
  }

  /** Take a delivery due at `now` for one try, so two senders never send it twice. */
  claim(id: number, now: string, until: string): boolean {
    return (
      this.sql.run(
        `UPDATE webhook_deliveries SET next_attempt_at = ?
         WHERE id = ? AND status = 'pending' AND next_attempt_at <= ?`,
        until,
        id,
        now,
      ).changes === 1
    );
  }

  /** The outcome of one try; `next` is when to try again, or null for a final status. */
  attempted(
    id: number,
    outcome: {
      status: DeliveryRow['status'];
      responseStatus: number | null;
      error: string | null;
      durationMs: number;
      next: string | null;
    },
  ): void {
    this.sql.run(
      `UPDATE webhook_deliveries SET status = ?, attempts = attempts + 1, response_status = ?,
         error = ?, duration_ms = ?, last_attempt_at = ?, next_attempt_at = ? WHERE id = ?`,
      outcome.status,
      outcome.responseStatus,
      outcome.error,
      outcome.durationMs,
      timestamp(),
      outcome.next,
      id,
    );
  }

  /** Forget deliveries created before `before` that are no longer waiting. */
  prune(before: string): number {
    return this.sql.run(
      "DELETE FROM webhook_deliveries WHERE created_at < ? AND status != 'pending'",
      before,
    ).changes;
  }
}
