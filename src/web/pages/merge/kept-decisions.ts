/**
 * A merge page's decisions, kept past the tab for the person who made them (kept.ts), so closing
 * it and coming back finds them. They are checked against the conflicts again as pages come in
 * (heldDecisions), so a decision kept from before is never sent against values nobody looked at.
 * Merging, or the request closing, lets them go.
 */
import { KEPT, readKept, writeKept } from '../../kept';
import { NO_DECISIONS, type HeldDecisions } from './decisions';

const isTextRecord = (value: unknown): value is Record<string, string> =>
  typeof value === 'object' &&
  value !== null &&
  Object.values(value).every((entry) => typeof entry === 'string');

/** How many decisions a page holds, on its pages or set aside. */
export function decisionCount(held: HeldDecisions): number {
  return Object.keys(held.resolutions).length + Object.keys(held.setAside).length;
}

/** The decisions kept for a change request; none when nothing (or nothing readable) is kept. */
export function readKeptDecisions(crId: number): HeldDecisions {
  const text = readKept(KEPT.decisions(crId));
  if (!text) return NO_DECISIONS;
  try {
    const kept: unknown = JSON.parse(text);
    if (typeof kept !== 'object' || kept === null) return NO_DECISIONS;
    const { resolutions, setAside, madeOn, seenOn, dropped, lapsed } = kept as Record<
      string,
      unknown
    >;
    if (![resolutions, setAside, madeOn, seenOn].every(isTextRecord)) return NO_DECISIONS;
    return {
      ...NO_DECISIONS,
      resolutions: resolutions as Record<string, string>,
      setAside: setAside as Record<string, string>,
      madeOn: madeOn as Record<string, string>,
      seenOn: seenOn as Record<string, string>,
      dropped: Array.isArray(dropped) ? (dropped as HeldDecisions['dropped']) : [],
      lapsed: typeof lapsed === 'number' ? lapsed : 0,
    };
  } catch {
    return NO_DECISIONS;
  }
}

/** Keeps the decisions, or lets them go when there are none (merged, or all taken back). */
export function keepDecisions(crId: number, held: HeldDecisions): void {
  writeKept(KEPT.decisions(crId), decisionCount(held) > 0 ? JSON.stringify(held) : '');
}
