/**
 * Engine work a page waits for only so long. Past its deadline the page is
 * answered with the work marked as still running; the work goes on in the
 * worker, and the next ask shares it (the results cache keeps one run per
 * key) or finds it done.
 */
import type { Logger } from '../log';

/** Work not done by the deadline: it goes on, and the answer says so. */
export const STILL_RUNNING = Symbol('still running');

/** `work`'s result if it is in by `until` (a moment, in ms), else STILL_RUNNING; with no `until`, waits. */
export async function inTime<T>(
  work: Promise<T>,
  until: number | undefined,
  log: Logger,
  what: string,
): Promise<T | typeof STILL_RUNNING> {
  if (until === undefined) return work;
  let timer: NodeJS.Timeout | undefined;
  const late = new Promise<typeof STILL_RUNNING>((resolve) => {
    timer = setTimeout(() => resolve(STILL_RUNNING), Math.max(0, until - Date.now()));
  });
  try {
    const result = await Promise.race([work, late]);
    // nobody waits for it now: a failure is logged, and the next ask runs it again
    if (result === STILL_RUNNING)
      work.catch((error: unknown) =>
        log.warn(`${what} failed after its page was answered`, {
          error: error instanceof Error ? error.message : String(error),
        }),
      );
    return result;
  } finally {
    clearTimeout(timer);
  }
}
