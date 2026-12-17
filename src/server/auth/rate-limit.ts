/**
 * Counting attempts in memory, by key (an address, an account, or both), in
 * fixed windows. One server process (D1) means one count; a restart forgets
 * it, which only gives an attacker a fresh window, not a way around the limit.
 *
 * Memory is bounded: a limit holds at most MAX_KEYS windows. When it is full,
 * windows that have ended go first, and if none has, the thousand that
 * started first. Windows are kept in the order they started, so sweeping
 * (every minute, from services.ts) and dropping stop at the first window they
 * keep; an attempt never scans the rest.
 */
import { isIP } from 'node:net';
import { HttpError } from '../errors';

/** At most this many keys per limit: about 2 MB. */
export const MAX_KEYS = 10_000;
/**
 * How many live windows go at once when a limit is full. A Map keeps deleted
 * entries as holes until it compacts, so finding the oldest walks past them:
 * dropping a batch at a time pays that walk once per thousand new keys.
 */
const DROP_AT_ONCE = 1_000;

interface Window {
  count: number;
  endsAt: number;
}

export class RateLimit {
  /** oldest window first: a key whose window starts again moves to the end */
  private readonly windows = new Map<string, Window>();

  constructor(
    /** attempts allowed in a window */
    private readonly max: number,
    private readonly windowMs: number,
    /** what is being limited, in the refusal: "Too many sign-in attempts" */
    private readonly what: string,
    private readonly now: () => number = () => Date.now(),
  ) {}

  /** How many keys are held. */
  get size(): number {
    return this.windows.size;
  }

  /** Count an attempt for `key`; over the limit, refuse it with 429 and when to try again. */
  take(key: string): void {
    const now = this.now();
    let window = this.windows.get(key);
    // the clock went back: the window lasts its own length from now, no longer
    if (window && window.endsAt - now > this.windowMs) window.endsAt = now + this.windowMs;
    if (!window || window.endsAt <= now) {
      this.windows.delete(key);
      // full: drop what has ended, and only then the live window that started first
      if (this.windows.size >= MAX_KEYS && this.sweep() === 0) this.dropOldest();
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

  /** Refuse with 429, as `take` would, when `key` has used its window up; count nothing. */
  check(key: string): void {
    const now = this.now();
    const window = this.windows.get(key);
    if (!window || window.endsAt <= now || window.count < this.max) return;
    const seconds = Math.ceil((window.endsAt - now) / 1000);
    const minutes = Math.ceil(seconds / 60);
    throw new HttpError(
      'rate_limited',
      `${this.what}. Try again in ${minutes} minute${minutes === 1 ? '' : 's'}.`,
      {},
      { retryAfterSeconds: seconds },
    );
  }

  /**
   * Count `n` more attempts for `key` without refusing this one: for work found to cost more
   * once done. The attempts after it are refused sooner.
   */
  charge(key: string, n: number): void {
    const now = this.now();
    let window = this.windows.get(key);
    if (!window || window.endsAt <= now) {
      this.windows.delete(key);
      if (this.windows.size >= MAX_KEYS && this.sweep() === 0) this.dropOldest();
      window = { count: 0, endsAt: now + this.windowMs };
      this.windows.set(key, window);
    }
    window.count += n;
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

  /** Forget every window that has ended. Returns how many. */
  sweep(): number {
    const now = this.now();
    let swept = 0;
    for (const [key, window] of this.windows) {
      // the rest started later, so they end later
      if (window.endsAt > now) break;
      this.windows.delete(key);
      swept++;
    }
    return swept;
  }

  private dropOldest(): void {
    let dropped = 0;
    for (const key of this.windows.keys()) {
      if (dropped++ === DROP_AT_ONCE) break;
      this.windows.delete(key);
    }
  }
}

/**
 * The key a network address is limited by: an IPv4 address as it is, and an
 * IPv6 address by its /64, the block one subscriber is usually given, so
 * moving within it does not buy fresh attempts.
 */
export function addressKey(address: string): string {
  const ip = address.replace(/%.*$/, '');
  const mapped = /^::ffff:(\d{1,3}(?:\.\d{1,3}){3})$/i.exec(ip);
  if (mapped) return mapped[1];
  if (isIP(ip) !== 6) return ip;
  return `${ipv6Groups(ip).slice(0, 4).join(':')}::/64`;
}

/** The eight groups of an IPv6 address, in lower case without leading zeros. */
function ipv6Groups(ip: string): string[] {
  let text = ip.toLowerCase();
  // a dotted IPv4 ending is the last two groups
  const dotted = /(\d+)\.(\d+)\.(\d+)\.(\d+)$/.exec(text);
  if (dotted) {
    const [a, b, c, d] = dotted.slice(1).map(Number);
    text = `${text.slice(0, dotted.index)}${((a << 8) | b).toString(16)}:${((c << 8) | d).toString(16)}`;
  }
  const [head, tail] = text.split('::');
  const left = head ? head.split(':') : [];
  const right = tail ? tail.split(':') : [];
  const zeros = tail === undefined ? [] : Array<string>(8 - left.length - right.length).fill('0');
  return [...left, ...zeros, ...right].map((group) => Number.parseInt(group, 16).toString(16));
}
