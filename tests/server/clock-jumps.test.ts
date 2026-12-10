/**
 * The wall clock can jump: an operator or NTP sets it back or forward. Waits
 * are stored as moments, so a jump back would stretch them by the size of the
 * jump. None may last longer than its own length: a rate limit's window, a
 * webhook's hold-back, a delivery's wait before its next try. A jump forward
 * only ends them early, which is the same as the time having passed.
 */
import { describe, expect, it } from 'vitest';
import { RateLimit } from '../../src/server/auth/rate-limit';
import { seal } from '../../src/server/secret-box';
import { HOLD_MAX_MS, RETRY_AFTER_MS, sendDue } from '../../src/server/webhooks/sender';
import { addPeople, openTestServices } from './harness';

const MINUTE = 60_000;
const DAY = 24 * 60 * MINUTE;

describe('a rate limit', () => {
  it('never asks anyone to wait longer than its window when the clock goes back', () => {
    let now = 10 * DAY;
    const limit = new RateLimit(2, 10 * MINUTE, 'Too many', () => now);
    limit.take('ana');
    limit.take('ana');
    now -= DAY;
    let refused: { retryAfterSeconds?: number } | undefined;
    try {
      limit.take('ana');
    } catch (error) {
      refused = error as { retryAfterSeconds?: number };
    }
    // still over the limit, and told to wait at most the window
    expect(refused?.retryAfterSeconds).toBeGreaterThan(0);
    expect(refused?.retryAfterSeconds).toBeLessThanOrEqual(10 * 60);
  });

  it('starts a new window when the clock goes forward past the old one', () => {
    let now = 10 * DAY;
    const limit = new RateLimit(1, 10 * MINUTE, 'Too many', () => now);
    limit.take('ana');
    now += DAY;
    expect(() => limit.take('ana')).not.toThrow();
  });
});

describe('the webhook sender', () => {
  it('does not hold a webhook back, or wait to try again, longer than its own length when the clock goes back', async () => {
    const s = openTestServices();
    try {
      addPeople(s, [['own', 'Own', 'Owner']]);
      const workspaceId = s.wf.createWorkspace('Hooks', '', { members: { own: 'owner' } }).id;
      const hook = (path: string) =>
        s.db.webhooks.insert({
          workspaceId,
          // nothing listens on port 9: each try fails at once, and is recorded
          url: `http://127.0.0.1:9/${path}`,
          description: '',
          events: JSON.stringify(['file.created']),
          active: true,
          secret: seal('whsec_test', s.db.instanceKeys.get('secret-box')),
          createdBy: 'own',
        });
      const ping = (webhookId: number) => {
        const id = s.db.deliveries.queue({ webhookId, event: 'ping' });
        s.db.deliveries.setPayload(id, '{}');
        return id;
      };
      const settings = { allowPrivate: true, timeoutMs: 200 };
      const now = 10 * DAY;
      // held back until a minute from now, then the clock goes back a day
      const held = hook('held');
      const waiting = ping(held);
      s.db.webhooks.hold(held, new Date(now + MINUTE).toISOString());
      expect(await sendDue(s.db, settings, s.log, now - DAY)).toBe(1);
      expect(s.db.deliveries.get(waiting)?.attempts).toBe(1);
      // its next try set for later than the longest wait from now: due
      const retry = hook('retry');
      const later = ping(retry);
      s.db.webhooks.delete(held);
      const longest = Math.max(...RETRY_AFTER_MS);
      expect(HOLD_MAX_MS).toBeLessThan(longest);
      expect(await sendDue(s.db, settings, s.log, now)).toBe(1);
      expect(s.db.deliveries.get(later)?.attempts).toBe(1);
      expect(await sendDue(s.db, settings, s.log, now - DAY)).toBe(1);
      expect(s.db.deliveries.get(later)?.attempts).toBe(2);
    } finally {
      s.close();
    }
  });
});
