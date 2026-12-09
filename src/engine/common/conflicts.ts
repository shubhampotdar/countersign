/**
 * Conflict bookkeeping shared by the workbook and document merges. Every
 * conflict found is recorded together with the decision supplied for it, and
 * the merge carries on with that decision, or with a default until a person
 * decides.
 */
import type { MergeConflict, Resolutions } from '../types';

/** A resolution with this prefix carries text a person typed instead of picking a side. */
const TYPED_PREFIX = 'custom:';

/** The text typed to resolve a conflict, or undefined when a side or an option was picked. */
export function typedText(resolution: string): string | undefined {
  return resolution.startsWith(TYPED_PREFIX) ? resolution.slice(TYPED_PREFIX.length) : undefined;
}

export class ConflictLog {
  readonly conflicts: MergeConflict[] = [];

  constructor(private readonly resolutions: Resolutions) {}

  /** Record a conflict and return the decision for it: the supplied one, or `fallback`. */
  decide(conflict: MergeConflict, fallback: string): string {
    const resolution = this.resolutions[conflict.id];
    if (resolution !== undefined) conflict.resolution = resolution;
    this.conflicts.push(conflict);
    return resolution ?? fallback;
  }

  unresolved(): MergeConflict[] {
    return this.conflicts.filter((conflict) => conflict.resolution === undefined);
  }
}
