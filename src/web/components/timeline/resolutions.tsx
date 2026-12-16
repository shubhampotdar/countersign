/** Merge decisions in words, for the activity log and the evidence record. */
import { T } from '../../../shared/glossary';
import { CUSTOM_CHOICE_PREFIX } from '../../format';

const RESOLUTION_TEXT: Record<string, string> = {
  main: `kept ${T.main}`,
  branch: 'used the draft',
  // a replaced row and Main's edit of it: both rows stay, Main's first
  both: 'kept both',
  base: 'reverted to the starting point',
  keep: 'kept it',
  delete: 'deleted it',
  remove: 'removed it',
  accept: 'accepted as merged',
  clear: 'cleared',
  // rows that read two ways: an edit goes with its record, or stays on its row
  follow: 'moved the edit with its record',
  stay: 'kept the edit on its row',
};

/** A merge decision in words: "kept Main", "typed “4.25%”". */
export function resolutionText(choice: string | undefined): string {
  if (!choice) return 'undecided';
  if (choice.startsWith(CUSTOM_CHOICE_PREFIX))
    return `typed “${choice.slice(CUSTOM_CHOICE_PREFIX.length)}”`;
  return RESOLUTION_TEXT[choice] ?? choice;
}

/**
 * How many conflicts a merge decided each way, as its event counts them (`choices`): "12 kept
 * Main, 3 used the draft, 1 typed a value". Empty when the event does not say.
 */
export function choicesText(choices: Readonly<Record<string, number>>): string {
  return Object.entries(choices)
    .filter(([, count]) => count > 0)
    .map(
      ([choice, count]) =>
        `${count} ${choice === 'custom' ? 'typed a value' : resolutionText(choice)}`,
    )
    .join(', ');
}
