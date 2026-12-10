// @vitest-environment jsdom
/** Seam 6: kinds of change (in lists the app has no view for yet, such as sparklines) still show, as plain before-and-after rows. */
import { render, screen, within } from '@testing-library/react';
import { describe, expect, it, vi } from 'vitest';
import { OtherChanges } from '../../src/web/components/other-changes/OtherChanges';
import {
  KNOWN_DIFF_PARTS,
  kindName,
  otherChanges,
} from '../../src/web/components/other-changes/other-changes';

const diff = {
  sheets: [{ kind: 'sheet', label: 'Rent Roll', before: 'a', after: 'b' }],
  counts: { cell: 3 },
  sparklineGroups: [
    { kind: 'definedName', label: 'DiscountRate', before: '0.08', after: '0.075', scope: 'book' },
    { kind: 'definedName', label: 'ExitCap', before: null, after: '0.0625' },
  ],
  slicers: [{ kind: 'data-validation', label: 'B4:B9' }, { nonsense: true }, 'text'],
};

describe('otherChanges', () => {
  it('reads every list the app does not already read, and skips items without a kind and label', () => {
    expect(otherChanges(diff, KNOWN_DIFF_PARTS.xlsx)).toEqual([
      {
        id: 'sparklineGroups:0',
        kind: 'definedName',
        label: 'DiscountRate',
        before: '0.08',
        after: '0.075',
      },
      {
        id: 'sparklineGroups:1',
        kind: 'definedName',
        label: 'ExitCap',
        before: null,
        after: '0.0625',
      },
      {
        id: 'slicers:0',
        kind: 'data-validation',
        label: 'B4:B9',
        before: null,
        after: null,
      },
    ]);
  });

  it('finds nothing in a diff of only known parts', () => {
    expect(otherChanges({ blocks: [], counts: {}, summary: [] }, KNOWN_DIFF_PARTS.docx)).toEqual(
      [],
    );
  });

  it('names a kind in words', () => {
    expect(kindName('definedName')).toBe('Defined name');
    expect(kindName('data-validation')).toBe('Data validation');
  });
});

describe('OtherChanges', () => {
  it('shows a row per change with its kind, label, before and after', () => {
    render(<OtherChanges changes={otherChanges(diff, KNOWN_DIFF_PARTS.xlsx)} />);
    const rows = screen.getAllByTestId('other-change');
    expect(rows).toHaveLength(3);
    const first = within(rows[0]);
    expect(first.getByText('Defined name')).toBeTruthy();
    expect(first.getByText('DiscountRate')).toBeTruthy();
    expect(first.getByText('0.08')).toBeTruthy();
    expect(first.getByText('0.075')).toBeTruthy();
  });

  it('shows the label alone for an item with no before or after (review of B1)', () => {
    render(<OtherChanges changes={otherChanges(diff, KNOWN_DIFF_PARTS.xlsx)} />);
    const validation = screen.getAllByTestId('other-change')[2];
    expect(validation.textContent).not.toMatch(/not there|removed|→/);
    expect(within(validation).getByText('B4:B9')).toBeTruthy();
  });

  it('keeps two items with the same kind and label apart (review of B1)', () => {
    const twice = {
      slicers: [
        { kind: 'data-validation', label: 'B4:B9', after: 'Rent Roll' },
        { kind: 'data-validation', label: 'B4:B9', after: 'Assumptions' },
      ],
    };
    const warned = vi.spyOn(console, 'error').mockImplementation(() => undefined);
    render(<OtherChanges changes={otherChanges(twice, KNOWN_DIFF_PARTS.xlsx)} />);
    expect(warned).not.toHaveBeenCalled();
    warned.mockRestore();
    expect(screen.getAllByTestId('other-change')).toHaveLength(2);
  });

  it('shows nothing when there are no other changes', () => {
    const { container } = render(<OtherChanges changes={[]} />);
    expect(container.innerHTML).toBe('');
  });
});
