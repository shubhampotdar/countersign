/**
 * Decisions on a paged merge: the preview shows one page of the conflicts, so the decisions held
 * reach past it. A decision on another page is kept and sent while the versions it was made on
 * stand. Once Main or the draft moves it is set aside, never sent against values nobody looked
 * at again, and comes back when its page shows its conflict unchanged; a decision whose conflict
 * changed is dropped and named.
 */
import { describe, expect, it } from 'vitest';
import type { MergeConflict } from '../../src/shared/api/engine';
import {
  chooseOn,
  heldDecisions,
  NO_DECISIONS,
  type HeldDecisions,
} from '../../src/web/pages/merge/decisions';

function conflict(id: string, main = 'Main'): MergeConflict {
  return {
    id,
    kind: 'cell',
    sheet: 'S',
    location: id,
    description: 'Both changed it.',
    base: { exists: true, text: 'base' },
    main: { exists: true, text: main },
    branch: { exists: true, text: 'draft' },
    options: [],
    allowCustom: true,
  };
}

const ON = { mainVersionId: 1, draftVersionId: 2 };
const MOVED = { mainVersionId: 3, draftVersionId: 2 };
const A = conflict('A1');
const B = conflict('B1');

function decidedOnPages(): HeldDecisions {
  // A decided on the first page, B on the second, with the same versions
  const first = chooseOn(NO_DECISIONS, { ...ON, conflicts: [A] }, 'A1', 'main');
  return chooseOn(first, { ...ON, conflicts: [B] }, 'B1', 'branch');
}

describe('decisions on a paged merge', () => {
  it('keeps a decision made on another page while the versions stand', () => {
    const held = heldDecisions(decidedOnPages(), { ...ON, conflicts: [A] });
    expect(held.resolutions).toEqual({ A1: 'main', B1: 'branch' });
    expect(held.setAside).toEqual({});
  });

  it('is the same object when nothing changes, so the preview is not asked again for nothing', () => {
    const held = decidedOnPages();
    expect(heldDecisions(held, { ...ON, conflicts: [B] })).toBe(held);
  });

  it('sets aside a decision on another page once Main moves, and takes it back when seen unchanged', () => {
    const aside = heldDecisions(decidedOnPages(), { ...MOVED, conflicts: [A] });
    expect(aside.resolutions).toEqual({ A1: 'main' });
    expect(aside.setAside).toEqual({ B1: 'branch' });
    const back = heldDecisions(aside, { ...MOVED, conflicts: [B] });
    expect(back.resolutions).toEqual({ A1: 'main', B1: 'branch' });
    expect(back.setAside).toEqual({});
  });

  it('drops and names a decision whose conflict changed, on this page or when its page is seen', () => {
    const aside = heldDecisions(decidedOnPages(), { ...MOVED, conflicts: [A] });
    const changed = heldDecisions(aside, { ...MOVED, conflicts: [conflict('B1', 'Main again')] });
    expect(changed.resolutions).toEqual({ A1: 'main' });
    expect(changed.setAside).toEqual({});
    expect(changed.dropped).toEqual([{ id: 'B1', name: 'S!B1' }]);
  });

  it('takes a decision dropped off the list once it is made again', () => {
    const page = { ...MOVED, conflicts: [conflict('A1', 'Main again')] };
    const dropped = heldDecisions(decidedOnPages(), page);
    expect(dropped.dropped.map((d) => d.id)).toEqual(['A1']);
    expect(chooseOn(dropped, page, 'A1', 'branch').dropped).toEqual([]);
  });
});

describe('decisions whose conflict went away', () => {
  it('are dropped wherever they were held, and counted once to be said', () => {
    // Main moved: B's page is gone, so B is set aside, then the preview says B is no conflict now
    const aside = heldDecisions(decidedOnPages(), { ...MOVED, conflicts: [A] });
    expect(aside.setAside).toEqual({ B1: 'branch' });
    const gone = heldDecisions(aside, { ...MOVED, conflicts: [A], gone: ['B1'] });
    expect(gone.resolutions).toEqual({ A1: 'main' });
    expect(gone.setAside).toEqual({});
    expect(gone.lapsed).toBe(1);
    // the same answer seen again counts nothing twice
    expect(heldDecisions(gone, { ...MOVED, conflicts: [A], gone: ['B1'] })).toBe(gone);
  });

  it('a decision sent and gone in the same answer is dropped, not set aside', () => {
    const gone = heldDecisions(decidedOnPages(), { ...MOVED, conflicts: [A], gone: ['B1'] });
    expect(gone.resolutions).toEqual({ A1: 'main' });
    expect(gone.setAside).toEqual({});
    expect(gone.lapsed).toBe(1);
  });
});
