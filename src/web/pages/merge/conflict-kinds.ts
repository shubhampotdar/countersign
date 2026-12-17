/** Each kind of merge conflict in words, for the merge page and the evidence pack. */
import type { MergeConflict } from '../../../engine/browser';
import type { EvidenceConflict } from '../../../shared/api/evidence';

const KIND_TITLE: Record<MergeConflict['kind'], string> = {
  cell: 'Both sides changed this cell',
  'row-delete-edit': 'Row deleted on one side, edited on the other',
  'col-delete-edit': 'Column deleted on one side, edited on the other',
  'sheet-delete-edit': 'Sheet deleted on one side, edited on the other',
  'sheet-rename': 'Sheet renamed differently on both sides',
  'sheet-add-add': 'Both sides added a sheet with the same name',
  paragraph: 'Both sides changed this paragraph',
  'paragraph-delete-edit': 'Paragraph deleted on one side, edited on the other',
  'row-replace': 'Both sides replaced these rows with different ones',
  'col-replace': 'Both sides replaced these columns with different ones',
  'paragraph-replace': 'Both sides replaced these paragraphs with different ones',
  'row-replace-edit': 'Row replaced on one side, edited on the other',
  'row-reading': 'One side’s rows read two ways; the other side changed one of them',
  // a name, note, rule, header or the like: the conflict's own description says which
  item: 'Both sides changed this differently',
};

function isConflictKind(kind: string): kind is MergeConflict['kind'] {
  return Object.hasOwn(KIND_TITLE, kind);
}

/** A formula that points at something the other side deleted, by its conflict's id. */
export const DANGLING_REFERENCE_PREFIX = 'ref|';

/**
 * A paragraph one side rewrote where it stands: its wording against the starting point is mostly
 * struck and put in, unreadable as a redline, so each wording is shown plain first.
 */
export const REWRITE_PREFIX = 'pararewrite|';

/** A paragraph both sides moved to different places, by its conflict's id: decided by where. */
export const BOTH_MOVED_PREFIX = 'paramove|';

/**
 * Paragraph conflicts of one kind told apart by the engine's id: what happened to the paragraph,
 * so the heading says it (the description says which side did what).
 */
const PARAGRAPH_TITLES: readonly (readonly [string, string])[] = [
  [BOTH_MOVED_PREFIX, 'Both sides moved this paragraph, to different places'],
  ['pararewrite|', 'Paragraph rewritten on one side, edited on the other'],
  ['paramoved|', 'Paragraph moved and edited on one side, edited differently on the other'],
];

/** A conflict as far as its heading needs: its kind, its id, and which sides have the item. */
export interface TitledConflict {
  kind: string;
  id?: string;
  has?: { base: boolean; main: boolean; branch: boolean };
}

/**
 * The heading for a conflict, the one used wherever a conflict is shown (the merge page's card, the
 * evidence record). The evidence pack's kinds are any string, so a kind added later reads as a
 * conflict. An item only one side has (a name it added using a table column the other side
 * deleted) is headed by that, not by "both sides changed".
 */
export function conflictTitle({ kind, id, has }: TitledConflict): string {
  if (id?.startsWith(DANGLING_REFERENCE_PREFIX))
    return 'Formula points at something the other side deleted';
  if (kind === 'item' && has && !has.base && has.main !== has.branch)
    return 'Uses something the other side deleted';
  const paragraph =
    kind === 'paragraph' ? PARAGRAPH_TITLES.find(([at]) => id?.startsWith(at)) : null;
  if (paragraph) return paragraph[1];
  return isConflictKind(kind) ? KIND_TITLE[kind] : 'Both sides changed this differently';
}

/** The heading of a conflict as the merge preview shows it. */
export function mergeConflictTitle(conflict: MergeConflict): string {
  return conflictTitle({
    kind: conflict.kind,
    id: conflict.id,
    has: {
      base: conflict.base?.exists === true,
      main: conflict.main?.exists === true,
      branch: conflict.branch?.exists === true,
    },
  });
}

/** The heading of a conflict as the evidence record keeps it: a side without the item is null. */
export function evidenceConflictTitle(conflict: EvidenceConflict): string {
  return conflictTitle({
    kind: conflict.kind,
    id: conflict.id,
    has: {
      base: conflict.startingPoint !== null,
      main: conflict.main !== null,
      branch: conflict.draft !== null,
    },
  });
}
