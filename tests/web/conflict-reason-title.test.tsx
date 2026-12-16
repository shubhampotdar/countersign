// @vitest-environment jsdom
/**
 * A conflict over a name or rule that one side added using a table column the other side deleted is
 * not "both sides changed this": only one side has it. Its heading says what happened, and the side
 * that never had it reads "not there", not "removed".
 */
import { render, screen } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import { ItemConflictRow } from '../../src/web/components/item-changes/ItemRow';
import { conflictPlace } from '../../src/web/format';
import {
  conflictTitle,
  evidenceConflictTitle,
  mergeConflictTitle,
} from '../../src/web/pages/merge/conflict-kinds';
import { resolutionText } from '../../src/web/components/timeline/resolutions';
import type { EvidenceConflict } from '../../src/shared/api/evidence';
import type { MergeConflict } from '../../src/shared/api/engine';

const USES_DELETED: MergeConflict = {
  id: 'item|name:Ex',
  kind: 'item',
  sheet: '',
  location: 'Ex',
  description: 'The name Ex uses a column Main deleted.',
  base: undefined,
  main: undefined,
  branch: { exists: true, text: 'Table1[Extra]' },
  options: [],
  allowCustom: false,
};
const PERSON = { id: 'priya', name: 'Priya Shah', title: 'Analyst' };
/** The same conflict as the evidence record keeps it once decided. */
const RECORDED: EvidenceConflict = {
  id: USES_DELETED.id,
  kind: 'item',
  location: 'Ex',
  label: 'Ex',
  problem: USES_DELETED.description,
  startingPoint: null,
  main: null,
  draft: 'Table1[Extra]',
  decision: 'remove',
  decidedBy: PERSON,
  decidedAt: '2026-12-10T10:00:00.000Z',
};

describe('a conflict only one side has', () => {
  it('is headed by what happened, not "both sides changed"', () => {
    expect(mergeConflictTitle(USES_DELETED)).toBe('Uses something the other side deleted');
    // both sides have it: as before
    expect(
      mergeConflictTitle({
        ...USES_DELETED,
        base: { exists: true, text: 'a' },
        main: { exists: true, text: 'b' },
        branch: { exists: true, text: 'c' },
      }),
    ).toBe('Both sides changed this differently');
  });

  it('is headed the same in the evidence record as on the merge page, by the one function', () => {
    expect(evidenceConflictTitle(RECORDED)).toBe(mergeConflictTitle(USES_DELETED));
    expect(evidenceConflictTitle({ ...RECORDED, startingPoint: 'a', main: 'b' })).toBe(
      'Both sides changed this differently',
    );
  });

  it('a formula pointing at what the other side deleted, by its id, wherever it is shown', () => {
    const dangling = { ...USES_DELETED, id: 'ref|Inputs|B5', kind: 'cell' as const };
    expect(mergeConflictTitle(dangling)).toBe('Formula points at something the other side deleted');
    expect(evidenceConflictTitle({ ...RECORDED, id: dangling.id, kind: 'cell' })).toBe(
      'Formula points at something the other side deleted',
    );
    expect(conflictTitle({ kind: 'row-replace-edit' })).toBe(
      'Row replaced on one side, edited on the other',
    );
  });

  it('its decision in words, "remove" included', () => {
    expect(resolutionText('remove')).toBe('removed it');
  });

  it('the side that never had it reads "not there"', () => {
    render(
      <ItemConflictRow
        label="Ex"
        base={null}
        main={null}
        branch="Table1[Extra]"
        mainLabel="Main"
      />,
    );
    expect(screen.queryByText('(removed)')).toBeNull();
    expect(screen.getAllByText('(not there)')).toHaveLength(2);
  });

  it('a name in no sheet is placed by its name alone, once', () => {
    expect(conflictPlace(USES_DELETED)).toBe('Ex');
  });
});
