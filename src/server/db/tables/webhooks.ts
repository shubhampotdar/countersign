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
  /** goes up with each change of its settings, by a person or by the server turning it off */
  revision: number;
  /** tries in a row that failed, since the last that did not */
  consecutiveFailures: number;
  /** when the first of those failed; null while none has */
  failingSince: string | null;
  /** when and why the server turned it off after failing too long */
  disabledAt: string | null;
  disabledReason: string | null;
  /** after a try that got no answer in time, not tried again before this */
  heldUntil: string | null;
  /** events dropped for a full queue, since `droppedSince` */
  droppedCount: number;
  droppedSince: string | null;
}

/** What a new webhook is given; the rest starts empty. */
export type NewWebhook = Pick<
  WebhookRow,
  'workspaceId' | 'url' | 'description' | 'events' | 'active' | 'secret' | 'createdBy'
>;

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

  insert(w: NewWebhook): number {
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

  /** Change its settings, if still at `revision` when given; whether they were changed. */
  update(
    id: number,
    w: Pick<WebhookRow, 'url' | 'description' | 'events' | 'active'>,
    revision?: number,
  ): boolean {
    return (
      this.sql.run(
        // a change that changes nothing leaves the revision: what was shown is still so
        `UPDATE webhooks SET url = ?, description = ?, events = ?, active = ?,
           revision = revision + (url IS NOT ? OR description IS NOT ? OR events IS NOT ?
             OR active IS NOT ?)
         WHERE id = ? AND (? IS NULL OR revision = ?)`,
        w.url,
        w.description,
        w.events,
        w.active ? 1 : 0,
        w.url,
        w.description,
        w.events,
        w.active ? 1 : 0,
        id,
        revision ?? null,
        revision ?? null,
      ).changes === 1
    );
  }

  /** Replace the secret, if the revision is still `revision` (when given); whether it was. */
  setSecret(id: number, secret: string, revision?: number): boolean {
    return (
      this.sql.run(
        `UPDATE webhooks SET secret = ?, revision = revision + 1
         WHERE id = ? AND (? IS NULL OR revision = ?)`,
        secret,
        id,
        revision ?? null,
        revision ?? null,
      ).changes === 1
    );
  }

  /**
   * A try succeeded: the run of failures, if any, is over, and so is a run of
   * dropped events once nothing is left waiting.
   */
  succeeded(id: number): void {
    this.sql.run(
      `UPDATE webhooks SET consecutive_failures = 0, failing_since = NULL, held_until = NULL,
         dropped_count = CASE WHEN EXISTS (SELECT 1 FROM webhook_deliveries
           WHERE webhook_id = webhooks.id AND status = 'pending') THEN dropped_count ELSE 0 END,
         dropped_since = CASE WHEN EXISTS (SELECT 1 FROM webhook_deliveries
           WHERE webhook_id = webhooks.id AND status = 'pending') THEN dropped_since ELSE NULL END
       WHERE id = ?`,
      id,
    );
  }

  /** Not tried again before `until`. */
  hold(id: number, until: string): void {
    this.sql.run('UPDATE webhooks SET held_until = ? WHERE id = ?', until, id);
  }

  /** `count` events dropped at `at`; true when this starts a run of drops. */
  dropped(id: number, count: number, at: string): boolean {
    const before = this.sql.scalar('SELECT dropped_count AS n FROM webhooks WHERE id = ?', id);
    this.sql.run(
      `UPDATE webhooks SET dropped_count = dropped_count + ?,
         dropped_since = COALESCE(dropped_since, ?) WHERE id = ?`,
      count,
      at,
      id,
    );
    return before === 0;
  }

  /** A try failed at `at`; returns the run of failures it is part of. */
  failed(id: number, at: string): { count: number; since: string } | undefined {
    this.sql.run(
      `UPDATE webhooks SET consecutive_failures = consecutive_failures + 1,
         failing_since = COALESCE(failing_since, ?) WHERE id = ?`,
      at,
      id,
    );
    return this.sql.get<{ count: number; since: string }>(
      'SELECT consecutive_failures AS count, failing_since AS since FROM webhooks WHERE id = ?',
      id,
    );
  }

  /** Turned off by the server, with why. */
  disable(id: number, at: string, reason: string): void {
    this.sql.run(
      'UPDATE webhooks SET active = 0, disabled_at = ?, disabled_reason = ?, revision = revision + 1 WHERE id = ?',
      at,
      reason,
      id,
    );
  }

  /** Its run of failures forgotten, and the server's turning it off with it. */
  /** Start the count of failures again; a hold-back that has not run out stays. */
  clearFailures(id: number): void {
    this.sql.run(
      `UPDATE webhooks SET consecutive_failures = 0, failing_since = NULL, disabled_at = NULL,
         disabled_reason = NULL WHERE id = ?`,
      id,
    );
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

  /** How many of a webhook's deliveries wait to be sent. */
  pendingCount(webhookId: number): number {
    return this.sql.scalar(
      "SELECT COUNT(*) AS n FROM webhook_deliveries WHERE webhook_id = ? AND status = 'pending'",
      webhookId,
    );
  }

  /** Mark failed, with `error`, every pending delivery of a webhook but the newest `keep`. */
  dropPending(webhookId: number, keep: number, error: string): number {
    return this.sql.run(
      `UPDATE webhook_deliveries SET status = 'failed', next_attempt_at = NULL, error = ?
       WHERE id IN (SELECT id FROM webhook_deliveries WHERE webhook_id = ? AND status = 'pending'
                    ORDER BY id DESC LIMIT -1 OFFSET ?)`,
      error,
      webhookId,
      keep,
    ).changes;
  }

  /**
   * The pending delivery due at `now` to send next, of an active webhook not
   * held back, made by someone not in `busy`. People take turns, starting after
   * `after`, so one person's many webhooks count as one; within a person's,
   * the delivery due first goes first.
   */
  nextDue(
    now: string,
    busy: readonly string[],
    after: string,
    /** waits ending later than these were set before the clock went back: they are over */
    longest: { held: string; retry: string },
  ): (DeliveryRow & { createdBy: string }) | undefined {
    return this.sql.get<DeliveryRow & { createdBy: string }>(
      `SELECT d.*, w.created_by FROM webhook_deliveries d JOIN webhooks w ON w.id = d.webhook_id
       WHERE d.status = 'pending' AND (d.next_attempt_at <= ? OR d.next_attempt_at > ?) AND w.active = 1
         AND (w.held_until IS NULL OR w.held_until <= ? OR w.held_until > ?)
         AND w.created_by NOT IN (SELECT value FROM json_each(?))
       ORDER BY w.created_by <= ?, w.created_by, d.next_attempt_at, d.id LIMIT 1`,
      now,
      longest.retry,
      now,
      longest.held,
      JSON.stringify(busy),
      after,
    );
  }

  /** Take a delivery due at `now` for one try, so two senders never send it twice. */
  claim(id: number, now: string, until: string, longest: string): boolean {
    return (
      this.sql.run(
        `UPDATE webhook_deliveries SET next_attempt_at = ?
         WHERE id = ? AND status = 'pending' AND (next_attempt_at <= ? OR next_attempt_at > ?)`,
        until,
        id,
        now,
        longest,
      ).changes === 1
    );
  }

  /**
   * The outcome of one try; `next` is when to try again, or null for a final
   * status. Written only while the delivery is still in flight (pending): one
   * closed meanwhile (its webhook turned off) stays closed. Whether it was.
   */
  attempted(
    id: number,
    outcome: {
      status: DeliveryRow['status'];
      responseStatus: number | null;
      error: string | null;
      durationMs: number;
      next: string | null;
    },
  ): boolean {
    return (
      this.sql.run(
        `UPDATE webhook_deliveries SET status = ?, attempts = attempts + 1, response_status = ?,
         error = ?, duration_ms = ?, last_attempt_at = ?, next_attempt_at = ?
       WHERE id = ? AND status = 'pending'`,
        outcome.status,
        outcome.responseStatus,
        outcome.error,
        outcome.durationMs,
        timestamp(),
        outcome.next,
        id,
      ).changes === 1
    );
  }

  /**
   * The outcome of a try that was in flight when its webhook was turned off
   * and the delivery closed: it was sent once, and is not tried again. The
   * receiver may have taken it, so the log says what happened, not "not sent".
   */
  attemptedAfterClose(
    id: number,
    outcome: {
      ok: boolean;
      responseStatus: number | null;
      error: string | null;
      durationMs: number;
    },
  ): void {
    this.sql.run(
      `UPDATE webhook_deliveries SET status = ?, attempts = attempts + 1, response_status = ?,
         error = ?, duration_ms = ?, last_attempt_at = ?, next_attempt_at = NULL
       WHERE id = ? AND status = 'failed' AND attempts = 0`,
      outcome.ok ? 'delivered' : 'failed',
      outcome.responseStatus,
      outcome.ok
        ? null
        : `${(outcome.error ?? 'It failed').replace(/\.$/, '')}. The webhook was turned off while this was being sent, so it is not tried again.`,
      outcome.durationMs,
      timestamp(),
      id,
    );
  }

  /**
   * Forget deliveries no longer waiting that were created before `before`, or
   * are not among their webhook's newest `keep`.
   */
  prune(before: string, keep: number): number {
    return this.sql.run(
      `DELETE FROM webhook_deliveries WHERE status != 'pending' AND (created_at < ? OR id IN (
         SELECT id FROM (SELECT id, ROW_NUMBER() OVER (PARTITION BY webhook_id ORDER BY id DESC) AS n
                         FROM webhook_deliveries) WHERE n > ?))`,
      before,
      keep,
    ).changes;
  }
}
