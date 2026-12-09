/** Decisions on merge conflicts: what counts as decided, and what was combined without asking. */
import type { MergePreview } from '../../../shared/api/change-requests';
import { T } from '../../../shared/glossary';
import { CUSTOM_CHOICE_PREFIX, plural } from '../../format';

/** Conflict id → 'main' | 'branch' | 'base' | an option key | 'custom:<typed value>'. */
export type Resolutions = Readonly<Record<string, string>>;

/** A typed value counts as a decision once something is typed. */
export function isDecided(choice: string | undefined): boolean {
  if (choice === undefined) return false;
  return !choice.startsWith(CUSTOM_CHOICE_PREFIX) || choice.length > CUSTOM_CHOICE_PREFIX.length;
}

/** " (12 cells from Main, 3 cells from the draft, 2 rows inserted)", or nothing when there are no stats. */
export function combinedText(stats: MergePreview['stats'], isDoc: boolean): string {
  if (Object.keys(stats).length === 0) return '';
  const unit = isDoc ? 'paragraph' : 'cell';
  const fromMain = plural(stats.fromMain ?? 0, unit);
  const fromDraft = plural(stats.fromBranch ?? 0, unit);
  const rows =
    !isDoc && stats.rowsInserted ? `, ${plural(stats.rowsInserted, 'row')} inserted` : '';
  return ` (${fromMain} from ${T.main}, ${fromDraft} from the draft${rows})`;
}
