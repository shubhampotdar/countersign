/**
 * Counting attempts in memory, by key (an address, or an account), in fixed
 * windows. One server process (D1) means one count; a restart forgets it,
 * which only gives an attacker a fresh window, not a way around the limit.
 */
import { HttpError } from '../errors';

/** Above this many keys, windows that have ended are dropped on the next attempt. */
const SWEEP_ABOVE = 10_000;

export class RateLimit {
  private readonly windows = new Map<string, { count: number; endsAt: number }>();

  constructor(
    /** attempts allowed in a window */
    private readonly max: number,
    private readonly windowMs: number,
    /** what is being limited, in the refusal: "Too many sign-in attempts" */
    private readonly what: string,
    private readonly now: () => number = () => Date.now(),
  ) {}

  /** Count an attempt for `key`; over the limit, refuse it with 429 and when to try again. */
  take(key: string): void {
    const now = this.now();
    if (this.windows.size > SWEEP_ABOVE) this.sweep(now);
    let window = this.windows.get(key);
    if (!window || window.endsAt <= now) {
      window = { count: 0, endsAt: now + this.windowMs };
      this.windows.set(key, window);
    }
    window.count++;
    if (window.count > this.max) {
      const seconds = Math.ceil((window.endsAt - now) / 1000);
      const minutes = Math.ceil(seconds / 60);
      throw new HttpError(
        'rate_limited',
        `${this.what}. Try again in ${minutes} minute${minutes === 1 ? '' : 's'}.`,
        {},
        { retryAfterSeconds: seconds },
      );
    }
  }

  /** Forget the attempts of `key`, after one succeeded. */
  clear(key: string): void {
    this.windows.delete(key);
  }

  /** Take back one attempt of `key` that succeeded, so only failures count. */
  refund(key: string): void {
    const window = this.windows.get(key);
    if (window && window.count > 0) window.count--;
  }

  private sweep(now: number): void {
    for (const [key, window] of this.windows) if (window.endsAt <= now) this.windows.delete(key);
  }
}
