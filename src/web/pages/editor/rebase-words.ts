/**
 * A rebase's conflicts come in the engine's words, written for a change request's merge: "Main"
 * and "the draft". Putting edits on a newer version, Main's side is version N and the draft's is
 * the person's own edits, so those words are said as that. The server already names the two
 * options for the sides ("Use version N’s", "Keep yours"); the rest is said here.
 */
import type { ShownConflict } from '../../../shared/api/engine';

/** The engine's words for a merge, said for edits put on version `n`. */
export function rebaseWords(text: string, n: number): string {
  const said = text
    .replace(/\b(the|this) draft’s\b/gi, 'your')
    .replace(/\b(the|this) draft\b/gi, 'your edits')
    .replace(/\bMain’s\b/g, `version ${n}’s`)
    .replace(/\bMain\b/g, `version ${n}`)
    // a "’s" after "your" (from "the draft’s" at a sentence's end) reads as "yours"
    .replace(/\byour(?=[,.;:)]|$)/g, 'yours');
  return said.charAt(0).toUpperCase() + said.slice(1);
}

/** The server relabels these two itself. */
const RELABELLED = new Set(['main', 'branch']);

/** A conflict as a rebase shows it: its description and the engine-worded options said for it. */
export function asRebaseShown<C extends Pick<ShownConflict, 'description' | 'options'>>(
  conflict: C,
  n: number,
): C {
  return {
    ...conflict,
    description: rebaseWords(conflict.description, n),
    options: conflict.options.map((option) =>
      RELABELLED.has(option.key) ? option : { ...option, label: rebaseWords(option.label, n) },
    ),
  };
}
