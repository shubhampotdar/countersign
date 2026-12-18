/**
 * Every reason a chosen key column was not used has a sentence, and the evidence schema takes
 * each of them and no other: a reason the engine adds is said, never shown as a bare word or
 * refused by the schema.
 */
import { describe, expect, it } from 'vitest';
import { EvidencePack, KEY_NOT_USED_REASONS } from '../../src/shared/api/evidence';
import { REASONS_ARE_THE_ENGINES, WHY_NOT_KEYED } from '../../src/server/work/tasks/comparing';

const entry = (why: string) => ({
  sheet: 'S',
  by: 'content',
  uncertainRows: 0,
  keyNotUsed: { column: 1, header: 'No', why },
});
const rowMatching = EvidencePack.shape.whatChanged.shape.rowMatching;

describe('why a chosen key column was not used', () => {
  it('is the engine’s list, both ways', () => {
    expect(REASONS_ARE_THE_ENGINES).toBe(true);
  });

  it('has a sentence for each reason, and none for a reason not in the list', () => {
    expect(Object.keys(WHY_NOT_KEYED).toSorted()).toEqual([...KEY_NOT_USED_REASONS].toSorted());
    for (const why of KEY_NOT_USED_REASONS)
      expect(WHY_NOT_KEYED[why].trim().length).toBeGreaterThan(10);
  });

  it('is taken by the evidence schema for each reason, and refused for any other', () => {
    for (const why of KEY_NOT_USED_REASONS)
      expect(rowMatching.safeParse([entry(why)]).success).toBe(true);
    expect(rowMatching.safeParse([entry('because')]).success).toBe(false);
  });
});
