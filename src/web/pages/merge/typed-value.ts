/**
 * Which conflicts take a typed final value. The conflict card and the merge page's opening words
 * both go by it, so the page never promises a box a card does not show.
 */
import type { MergeConflict } from '../../../engine/browser';

/**
 * Both sides replaced the same rows or paragraphs, or one side's rows read two ways: one of the
 * offered blocks of lines stands, never typed ones.
 */
export const REPLACE_KINDS: ReadonlySet<MergeConflict['kind']> = new Set([
  'row-replace',
  'col-replace',
  'paragraph-replace',
  'row-replace-edit',
  'row-reading',
]);

export function takesTypedValue(conflict: MergeConflict): boolean {
  return conflict.allowCustom && !REPLACE_KINDS.has(conflict.kind);
}

/** How the page asks for decisions, offering typing only as far as the conflicts allow it. */
export function decideWords(conflicts: readonly MergeConflict[]): string {
  const typed = conflicts.filter(takesTypedValue).length;
  if (typed === 0) return 'For each item below, choose which version to keep.';
  if (typed === conflicts.length)
    return 'For each item below, choose which version to keep, or type the final value.';
  return 'For each item below, choose which version to keep; where a box is shown, you can type the final value instead.';
}
