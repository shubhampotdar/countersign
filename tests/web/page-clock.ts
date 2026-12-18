/**
 * Waiting in a page test for what the page does, not for a stretch of the machine's time. A wait
 * ends as soon as what it waits for is seen, however busy the machine is; one that never comes
 * fails saying what it waited for, rather than running out quietly and leaving the case to fail
 * later for a reason that is not the cause. Under fake timers the page's time moves only when a
 * test moves it, so a case lasts as long as the page's own work, not the machine's.
 *
 * Some of the page's work is real, not timed: a page the app loads lazily, a file read. So each
 * step of a wait also lets the machine take one turn, and a wait gives up only once the machine
 * has had 10 s as well, so a slow machine is not taken for a page that never answered.
 */
import { act } from '@testing-library/react';
import { vi } from 'vitest';

/** Kept before any test fakes them: a turn of the machine, and how long one has been waiting. */
const realSetTimeout = globalThis.setTimeout;
const realNow = performance.now.bind(performance);

/** How long the machine has to do the page's real work before a wait gives up. */
const MACHINE_MS = 10_000;

/** One step of the page's time, and how many a wait takes at most (6 s of the page's time). */
const STEP_MS = 10;
const STEPS = 600;

/** One turn of the machine: what is ready (a loaded module, a read file) goes on. */
async function machineTurn(): Promise<void> {
  await act(async () => {
    await new Promise<void>((resolve) => {
      realSetTimeout(resolve, 0);
    });
  });
}

/** Moves the page's time on by `ms`, running what comes due and what React does in answer. */
export async function passTime(ms: number): Promise<void> {
  await act(async () => {
    await vi.advanceTimersByTimeAsync(ms);
  });
}

/** Lets what is already under way finish (answers given, React's updates), moving no time. */
export async function settle(): Promise<void> {
  await act(async () => {
    await Promise.resolve();
  });
}

function notSeen(seen: () => boolean, after: string): Error {
  return new Error(`not seen ${after}: ${String(seen)}`);
}

/** Waits until `seen` holds, the page's time standing still; fails if it never does. */
export async function until(seen: () => boolean): Promise<void> {
  const started = realNow();
  while (!seen()) {
    if (realNow() - started > MACHINE_MS) throw notSeen(seen, `in ${MACHINE_MS / 1000} s`);
    await machineTurn();
  }
}

/**
 * Waits, as `until` does, until `check` stops throwing, then runs it once more so a case that
 * never comes fails with the check's own words. Testing Library's waitFor in its place would move
 * the faked clock without giving the machine a turn.
 */
export async function untilHolds(check: () => void): Promise<void> {
  const holds = (): boolean => {
    try {
      check();
      return true;
    } catch {
      return false;
    }
  };
  await until(holds).catch(() => undefined);
  check();
}

/**
 * Waits until `seen` holds, moving the page's (fake) time on in steps of `stepMs`, `steps` at
 * most; fails if it never does.
 */
export async function passUntil(
  seen: () => boolean,
  { stepMs = STEP_MS, steps = STEPS }: { stepMs?: number; steps?: number } = {},
): Promise<void> {
  for (let step = 0; step < steps; step += 1) {
    if (seen()) return;
    await machineTurn();
    await passTime(stepMs);
  }
  // all the page's time has passed; the machine may still be doing the page's real work
  await until(seen).catch(() => {
    throw notSeen(seen, `in ${(stepMs * steps) / 1000} s of the page's time`);
  });
}
