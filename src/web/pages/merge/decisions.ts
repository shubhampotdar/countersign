/** Decisions on merge conflicts: what counts as decided, and what was combined without asking. */
import type { MergePreview } from '../../../shared/api/change-requests';
import type { MergeConflict } from '../../../shared/api/engine';
import { T } from '../../../shared/glossary';
import { conflictPlace, CUSTOM_CHOICE_PREFIX, NOT_KNOWN, plural } from '../../format';

/** Conflict id → 'main' | 'branch' | 'base' | an option key | 'custom:<typed value>'. */
export type Resolutions = Readonly<Record<string, string>>;

/** A typed value counts as a decision once something is typed. */
export function isDecided(choice: string | undefined): boolean {
  if (choice === undefined) return false;
  return !choice.startsWith(CUSTOM_CHOICE_PREFIX) || choice.length > CUSTOM_CHOICE_PREFIX.length;
}

/**
 * " (12 cells from Main, 3 cells from the draft, 1 cell both changed, 2 rows inserted, 1 row deleted)", or nothing when there are no
 * stats (null while Main has not moved: no merge ran, so there is nothing to count). Each number is
 * the engine's; one the answer does not carry is said to be not known.
 */
export function combinedText(stats: MergePreview['stats'], isDoc: boolean): string {
  if (!stats) return '';
  const unit = isDoc ? 'paragraph' : 'cell';
  const fromMain = taken(stats.fromMain, unit);
  const fromDraft = taken(stats.fromBranch, unit);
  // changed on both sides and combined (the same change, or a document's edits to different sentences)
  const both = stats.both ? `, ${plural(stats.both, unit)} both changed` : '';
  const inserted = 'rowsInserted' in stats ? stats.rowsInserted : 0;
  const deleted = 'rowsDeleted' in stats ? stats.rowsDeleted : 0;
  const rows =
    (!isDoc && inserted ? `, ${plural(inserted, 'row')} inserted` : '') +
    (!isDoc && deleted ? `, ${plural(deleted, 'row')} deleted` : '');
  return ` (${fromMain} from ${T.main}, ${fromDraft} from the draft${both}${rows})`;
}

/** "12 cells", or "cells (how many not known)". */
function taken(n: number | undefined, unit: string): string {
  return n === undefined ? `${unit}s (how many ${NOT_KNOWN})` : plural(n, unit);
}

/** What a decision was made on: the conflict's three sides and its choices, not its id or wording. */
export function decidedOn(conflict: MergeConflict): string {
  return JSON.stringify([conflict.base, conflict.main, conflict.branch, conflict.options]);
}

/** A page of a merge preview: its conflicts and the versions they were worked out on. */
export type PreviewPage = Pick<MergePreview, 'mainVersionId' | 'draftVersionId'> & {
  readonly conflicts: readonly MergeConflict[];
  /** ids of decisions sent or held that are no conflict now (Main or the draft moved) */
  readonly gone?: readonly string[];
};

/** A conflict whose decision was dropped, by the name the page gives it. */
export interface DroppedDecision {
  readonly id: string;
  readonly name: string;
}

/**
 * The decisions a merge page holds. The preview shows one page of the conflicts, so they reach
 * past what is on screen: each is checked against its conflict as a page showed it, on the
 * versions of Main and of the draft that page was worked out on.
 */
export interface HeldDecisions {
  /** the decisions sent with the preview and the merge */
  readonly resolutions: Resolutions;
  /** decisions on other pages made before Main or the draft moved: kept, sent once seen again */
  readonly setAside: Resolutions;
  /** each decision's conflict as it was when the decision was made (`decidedOn`) */
  readonly madeOn: Readonly<Record<string, string>>;
  /** the versions each decision was last seen to stand on */
  readonly seenOn: Readonly<Record<string, string>>;
  /** decisions dropped because their conflict changed, until made again */
  readonly dropped: readonly DroppedDecision[];
  /** how many decisions were dropped because their conflict went away, to say so once */
  readonly lapsed: number;
}

export const NO_DECISIONS: HeldDecisions = {
  resolutions: {},
  setAside: {},
  madeOn: {},
  seenOn: {},
  dropped: [],
  lapsed: 0,
};

const versionsKey = (page: PreviewPage): string => `${page.mainVersionId}/${page.draftVersionId}`;

const without = <T>(record: Readonly<Record<string, T>>, id: string): Record<string, T> =>
  Object.fromEntries(Object.entries(record).filter(([key]) => key !== id));

/**
 * The decisions held, checked against a page of the preview. One whose conflict is on the page
 * stands if the conflict still has the values it was decided on, and is dropped otherwise (after
 * Main moves a conflict can keep its id with new values: a decision on the old ones is made
 * again, never sent against values nobody looked at). One on another page is kept while the
 * versions it was seen on stand, and set aside once they move, until its page is seen. Nothing
 * changed gives back the same object. First of all, one whose conflict is no conflict now (`gone`:
 * Main or the draft moved and it went away) is dropped wherever it was held, and counted to be
 * said once; nothing is left set aside for a page that no longer exists.
 */
export function heldDecisions(held: HeldDecisions, page: PreviewPage): HeldDecisions {
  const on = versionsKey(page);
  const resolutions: Record<string, string> = { ...held.resolutions };
  const setAside: Record<string, string> = { ...held.setAside };
  const madeOn: Record<string, string> = { ...held.madeOn };
  const seenOn: Record<string, string> = { ...held.seenOn };
  let dropped = [...held.dropped];
  let lapsed = held.lapsed;
  let changed = false;
  for (const id of page.gone ?? []) {
    if (resolutions[id] === undefined && setAside[id] === undefined) continue;
    changed = true;
    lapsed += 1;
    delete resolutions[id];
    delete setAside[id];
    delete madeOn[id];
    delete seenOn[id];
    dropped = dropped.filter((d) => d.id !== id);
  }
  const onPage = new Set<string>();
  for (const conflict of page.conflicts) {
    onPage.add(conflict.id);
    const choice = resolutions[conflict.id] ?? setAside[conflict.id];
    if (choice === undefined) continue;
    if (madeOn[conflict.id] === decidedOn(conflict)) {
      if (setAside[conflict.id] !== undefined || seenOn[conflict.id] !== on) changed = true;
      resolutions[conflict.id] = choice;
      delete setAside[conflict.id];
      seenOn[conflict.id] = on;
      continue;
    }
    changed = true;
    delete resolutions[conflict.id];
    delete setAside[conflict.id];
    delete madeOn[conflict.id];
    delete seenOn[conflict.id];
    dropped = [
      ...dropped.filter((d) => d.id !== conflict.id),
      { id: conflict.id, name: conflict.label ?? conflictPlace(conflict) },
    ];
  }
  for (const [id, choice] of Object.entries(resolutions)) {
    if (onPage.has(id) || seenOn[id] === on) continue;
    changed = true;
    setAside[id] = choice;
    delete resolutions[id];
  }
  return changed ? { resolutions, setAside, madeOn, seenOn, dropped, lapsed } : held;
}

/** The decisions held with `choice` made on a conflict of `page`. */
export function chooseOn(
  held: HeldDecisions,
  page: PreviewPage,
  conflictId: string,
  choice: string,
): HeldDecisions {
  const conflict = page.conflicts.find((c) => c.id === conflictId);
  if (!conflict) return held;
  return {
    resolutions: { ...held.resolutions, [conflictId]: choice },
    setAside: without(held.setAside, conflictId),
    madeOn: { ...held.madeOn, [conflictId]: decidedOn(conflict) },
    seenOn: { ...held.seenOn, [conflictId]: versionsKey(page) },
    dropped: held.dropped.filter((d) => d.id !== conflictId),
    lapsed: held.lapsed,
  };
}

/** The decisions held with none made on a conflict. */
export function undecide(held: HeldDecisions, conflictId: string): HeldDecisions {
  return {
    ...held,
    resolutions: without(held.resolutions, conflictId),
    setAside: without(held.setAside, conflictId),
  };
}
