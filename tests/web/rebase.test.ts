/**
 * Two people change the same form's list or map from the same starting value; the second to save
 * is refused and their change is put on the first's, item by item. Whatever they did: a change
 * only one of them made survives, an item both changed differently is a clash shown with both
 * values, and nothing is removed that neither of them removed.
 */
import { assert, constantFrom, dictionary, property, record, uniqueArray } from 'fast-check';
import { describe, expect, it } from 'vitest';
import { rebaseList, rebaseMap } from '../../src/web/rebase';

const ITEMS = ['Rent check', 'Cap check', 'David check', 'Totals', 'Debt check', 'Tie-out'];

/** A start, and two people's versions of it: each drops some items and adds others. */
const listCase = record({
  shown: uniqueArray(constantFrom(...ITEMS)),
  mineAdds: uniqueArray(constantFrom(...ITEMS)),
  mineDrops: uniqueArray(constantFrom(...ITEMS)),
  theirsAdds: uniqueArray(constantFrom(...ITEMS)),
  theirsDrops: uniqueArray(constantFrom(...ITEMS)),
});

const changed = (base: string[], adds: string[], drops: string[]): string[] => [
  ...base.filter((item) => !drops.includes(item)),
  ...adds.filter((item) => !base.includes(item)),
];

describe('a list changed by two people at once', () => {
  it('keeps both people’s additions and removals, and removes nothing else', () => {
    assert(
      property(listCase, ({ shown, mineAdds, mineDrops, theirsAdds, theirsDrops }) => {
        const mine = changed(shown, mineAdds, mineDrops);
        const newest = changed(shown, theirsAdds, theirsDrops);
        const result = rebaseList(shown, mine, newest);
        for (const item of ITEMS) {
          const iRemoved = shown.includes(item) && !mine.includes(item);
          const theyRemoved = shown.includes(item) && !newest.includes(item);
          const iAdded = !shown.includes(item) && mine.includes(item);
          const theyAdded = !shown.includes(item) && newest.includes(item);
          const kept = shown.includes(item) && !iRemoved && !theyRemoved;
          expect(result.includes(item), item).toBe(
            (iAdded || theyAdded || kept) && !iRemoved && !theyRemoved,
          );
        }
        expect(new Set(result).size).toBe(result.length);
      }),
    );
  });

  it('David added David check while Priya added Cap check: both are there', () => {
    expect(
      rebaseList(['Rent check'], ['Rent check', 'Cap check'], ['Rent check', 'David check']),
    ).toEqual(['Rent check', 'David check', 'Cap check']);
  });
});

const PEOPLE = ['david', 'priya', 'sarah', undefined];
const KEYS = ['Rent check', 'Cap check', 'Totals'];
const mapOf = dictionary(constantFrom(...KEYS), constantFrom('david', 'priya', 'sarah'));
const edits = dictionary(constantFrom(...KEYS), constantFrom(...PEOPLE));

function applied(
  base: Record<string, string>,
  change: Record<string, string | undefined>,
): Record<string, string> {
  const result = { ...base };
  for (const [key, value] of Object.entries(change)) {
    if (value === undefined) delete result[key];
    else result[key] = value;
  }
  return result;
}

describe('a map changed by two people at once', () => {
  it('keeps every change only one made, shows a clash for each item both changed differently, and drops nothing unseen', () => {
    assert(
      property(mapOf, edits, edits, (shown, myEdits, theirEdits) => {
        const mine = applied(shown, myEdits);
        const newest = applied(shown, theirEdits);
        const { value, clashes } = rebaseMap(shown, mine, newest);
        for (const key of KEYS) {
          const iChanged = mine[key] !== shown[key];
          const theyChanged = newest[key] !== shown[key];
          const clash = clashes.find((c) => c.key === key);
          if (iChanged && theyChanged && mine[key] !== newest[key]) {
            expect(clash, key).toEqual({ key, mine: mine[key], theirs: newest[key] });
            // until chosen, theirs stays: nothing of theirs goes unseen
            expect(value[key]).toBe(newest[key]);
          } else {
            expect(clash, key).toBeUndefined();
            expect(value[key], key).toBe(iChanged ? mine[key] : newest[key]);
          }
        }
      }),
    );
  });
});
