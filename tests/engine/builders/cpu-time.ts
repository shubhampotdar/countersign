/**
 * Time the engine spends, as CPU time this process used, not as time on the
 * clock. A budget in a test is about the code's cost (one pass, not one per
 * cell; a refusal before anything is expanded): CPU time stays that cost on a
 * machine busy with other work, where the clock also counts the time this
 * process waited for a core, and clean copies failed a different test on each
 * run under load (round 18).
 *
 * Each test file runs in its own process (vitest's forks pool), one test at a
 * time, so the process's CPU time over a call is that call's (with its
 * garbage collection, which is part of its cost).
 */

/** A point to measure CPU time from. */
export const cpuStart = (): NodeJS.CpuUsage => process.cpuUsage();

/** CPU milliseconds since `start`. */
export function cpuMsSince(start: NodeJS.CpuUsage): number {
  const used = process.cpuUsage(start);
  return (used.user + used.system) / 1000;
}
