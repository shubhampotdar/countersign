/** Decisions on merge conflicts: what counts as decided, and what was combined without asking. */
import type { MergePreview } from '../../../shared/api/change-requests';
import type { MergeConflict } from '../../../shared/api/engine';
import { T } from '../../../shared/glossary';
import { CUSTOM_CHOICE_PREFIX, NOT_KNOWN, plural } from '../../format';

/** Conflict id → 'main' | 'branch' | 'base' | an option key | 'custom:<typed value>'. */
export type Resolutions = Readonly<Record<string, string>>;

/** A typed value counts as a decision once something is typed. */
export function isDecided(choice: string | undefined): boolean {
  if (choice === undefined) return false;
  return !choice.startsWith(CUSTOM_CHOICE_PREFIX) || choice.length > CUSTOM_CHOICE_PREFIX.length;
}

/**
 * " (12 cells from Main, 3 cells from the draft, 2 rows inserted)", or nothing when there are no
 * stats (null while Main has not moved: no merge ran, so there is nothing to count). Each number is
 * the engine's; one the answer does not carry is said to be not known.
 */
export function combinedText(stats: MergePreview['stats'], isDoc: boolean): string {
  if (!stats) return '';
  const unit = isDoc ? 'paragraph' : 'cell';
  const fromMain = taken(stats.fromMain, unit);
  const fromDraft = taken(stats.fromBranch, unit);
  const inserted = 'rowsInserted' in stats ? stats.rowsInserted : 0;
  const rows = !isDoc && inserted ? `, ${plural(inserted, 'row')} inserted` : '';
  return ` (${fromMain} from ${T.main}, ${fromDraft} from the draft${rows})`;
}

/** "12 cells", or "cells (how many not known)". */
function taken(n: number | undefined, unit: string): string {
  return n === undefined ? `${unit}s (how many ${NOT_KNOWN})` : plural(n, unit);
}

/** What a decision was made on: the conflict's three sides and its choices, not its id or wording. */
export function decidedOn(conflict: MergeConflict): string {
  return JSON.stringify([conflict.base, conflict.main, conflict.branch, conflict.options]);
}

/**
 * The decisions that still stand: those whose conflict still has the values it was decided on.
 * After Main moves, a conflict can keep its id with new values; a decision on the old ones is
 * dropped, to be made again, never sent against values nobody looked at.
 */
export function standingDecisions(
  resolutions: Resolutions,
  madeOn: Readonly<Record<string, string>>,
  conflicts: readonly MergeConflict[],
): { standing: Resolutions; dropped: MergeConflict[] } {
  const now = new Map(conflicts.map((conflict) => [conflict.id, decidedOn(conflict)]));
  const stands = (id: string): boolean => madeOn[id] !== undefined && madeOn[id] === now.get(id);
  const standing = Object.fromEntries(Object.entries(resolutions).filter(([id]) => stands(id)));
  // a decision on a conflict that is gone altogether needs no deciding again
  const dropped = conflicts.filter((c) => resolutions[c.id] !== undefined && !stands(c.id));
  return { standing, dropped };
}
