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
import { conflictTitle } from '../../src/web/pages/merge/conflict-kinds';

const USES_DELETED = {
  kind: 'item',
  sheet: '',
  location: 'Ex',
  base: undefined,
  main: undefined,
  branch: { exists: true, text: 'Table1[Extra]' },
};

describe('a conflict only one side has', () => {
  it('is headed by what happened, not "both sides changed"', () => {
    expect(conflictTitle(USES_DELETED.kind, USES_DELETED)).toBe(
      'Uses something the other side deleted',
    );
    // both sides have it: as before
    expect(
      conflictTitle('item', {
        base: { exists: true, text: 'a' },
        main: { exists: true, text: 'b' },
        branch: { exists: true, text: 'c' },
      }),
    ).toBe('Both sides changed this differently');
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
