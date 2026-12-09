/** Times in words, for the past (when something happened) and the future (when something ends). */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { relTime } from '../../src/web/format';

const NOW = new Date('2026-12-10T12:00:00.000Z');
const at = (msFromNow: number): string => new Date(NOW.getTime() + msFromNow).toISOString();
const MINUTE = 60_000;
const HOUR = 60 * MINUTE;
const DAY = 24 * HOUR;

beforeEach(() => {
  vi.useFakeTimers();
  vi.setSystemTime(NOW);
});
afterEach(() => {
  vi.useRealTimers();
});

describe('relTime', () => {
  it('says how long ago something happened', () => {
    expect(relTime(at(-10_000))).toBe('just now');
    expect(relTime(at(-5 * MINUTE))).toBe('5 min ago');
    expect(relTime(at(-3 * HOUR))).toBe('3 h ago');
    expect(relTime(at(-DAY))).toBe('yesterday');
    expect(relTime(at(-4 * DAY))).toBe('4 days ago');
  });

  it('says how long until something in the future, such as an invitation ending', () => {
    // before the fix, every future time read "just now"
    expect(relTime(at(5 * MINUTE))).toBe('in 5 min');
    expect(relTime(at(3 * HOUR))).toBe('in 3 h');
    expect(relTime(at(DAY))).toBe('tomorrow');
    expect(relTime(at(7 * DAY - HOUR))).toBe('in 7 days');
    // further ahead, the date
    expect(relTime(at(10 * DAY))).toBe(
      new Date(at(10 * DAY)).toLocaleDateString(undefined, {
        month: 'short',
        day: 'numeric',
      }),
    );
  });
});
