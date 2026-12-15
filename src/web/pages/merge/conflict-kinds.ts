/** Each kind of merge conflict in words, for the merge page and the evidence pack. */
import type { MergeConflict } from '../../../engine/browser';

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
  // a name, note, rule, header or the like: the conflict's own description says which
  item: 'Both sides changed this differently',
};

function isConflictKind(kind: string): kind is MergeConflict['kind'] {
  return Object.hasOwn(KIND_TITLE, kind);
}

/** What a side holds, as far as the heading needs: whether it has the item at all. */
type Held = { readonly exists: boolean; readonly text?: string } | null | undefined;

/**
 * The heading for a conflict of this kind; the evidence pack's kinds are any string, so a kind added
 * later reads as a conflict. An item only one side has (a name it added using a table column the
 * other side deleted) is headed by that, not by "both sides changed".
 */
export function conflictTitle(
  kind: string,
  sides?: { base?: Held; main?: Held; branch?: Held },
): string {
  const has = (side: Held): boolean => side?.exists === true;
  if (kind === 'item' && sides && !has(sides.base) && has(sides.main) !== has(sides.branch))
    return 'Uses something the other side deleted';
  return isConflictKind(kind) ? KIND_TITLE[kind] : 'Both sides changed this differently';
}
