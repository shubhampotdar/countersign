/** Merge decisions in words, for the activity log and the evidence record. */
import type { ReactElement } from 'react';
import type { ResolvedConflict } from '../../../shared/api/records';
import { T } from '../../../shared/glossary';
import { CUSTOM_CHOICE_PREFIX, conflictPlace } from '../../format';

const RESOLUTION_TEXT: Record<string, string> = {
  main: `kept ${T.main}`,
  branch: 'used the draft',
  // a replaced row and Main's edit of it: both rows stay, Main's first
  both: 'kept both',
  base: 'reverted to the starting point',
  keep: 'kept it',
  delete: 'deleted it',
  accept: 'accepted as merged',
  clear: 'cleared',
};

/** A merge decision in words: "kept Main", "typed “4.25%”". */
export function resolutionText(choice: string | undefined): string {
  if (!choice) return 'undecided';
  if (choice.startsWith(CUSTOM_CHOICE_PREFIX))
    return `typed “${choice.slice(CUSTOM_CHOICE_PREFIX.length)}”`;
  return RESOLUTION_TEXT[choice] ?? choice;
}

export function ResolutionLine({ resolution }: { resolution: ResolvedConflict }): ReactElement {
  const isDocument = resolution.sheet === 'Document';
  // a paragraph is best named by its label; a cell by its address, with the label after it
  const place = isDocument ? (resolution.label ?? resolution.location) : conflictPlace(resolution);
  const label = resolution.label && !isDocument ? ` (${resolution.label})` : '';
  return (
    <div>
      • {place}
      {label}: {resolutionText(resolution.choice)}
    </div>
  );
}
