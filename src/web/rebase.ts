/**
 * A form's changes put on the newest value, item by item. A form shows a value; while the person
 * edits it, someone else may save another. The person's change is the difference between what
 * they were shown and what the form holds now (items added, removed or edited, by identity); that
 * difference is applied to the newest value, so nobody's change is undone unseen. An item both
 * changed, differently, is a clash: shown with both values, for the person to choose.
 */

/** A list of items known by identity (check names, people): its order is the newest's. */
export function rebaseList(
  shown: readonly string[],
  mine: readonly string[],
  newest: readonly string[],
): string[] {
  const removed = new Set(shown.filter((item) => !mine.includes(item)));
  const added = mine.filter((item) => !shown.includes(item) && !newest.includes(item));
  return [...newest.filter((item) => !removed.has(item)), ...added];
}

/** One item both changed, differently: `undefined` is "not there". */
export interface Clash<T> {
  key: string;
  mine: T | undefined;
  theirs: T | undefined;
}

export interface Rebased<T> {
  /** the newest, with every change of the person's that clashes with nobody's */
  value: Record<string, T>;
  /** where theirs is kept until the person chooses */
  clashes: Clash<T>[];
}

const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);

/** A map from identities to values (a check to whose reports count, a rule to its setting). */
export function rebaseMap<T>(
  shown: Readonly<Record<string, T>>,
  mine: Readonly<Record<string, T>>,
  newest: Readonly<Record<string, T>>,
): Rebased<T> {
  const value: Record<string, T> = { ...newest };
  const clashes: Clash<T>[] = [];
  for (const key of new Set([...Object.keys(shown), ...Object.keys(mine)])) {
    if (same(mine[key], shown[key])) continue;
    if (!same(newest[key], shown[key]) && !same(newest[key], mine[key])) {
      clashes.push({ key, mine: mine[key], theirs: newest[key] });
      continue;
    }
    if (mine[key] === undefined) delete value[key];
    else value[key] = mine[key];
  }
  return { value, clashes };
}

/** What changed under a list while the person was looking at it. */
export function listChanges(
  shown: readonly string[],
  newest: readonly string[],
): { added: string[]; removed: string[] } {
  return {
    added: newest.filter((item) => !shown.includes(item)),
    removed: shown.filter((item) => !newest.includes(item)),
  };
}
