// @vitest-environment jsdom
/**
 * Conflicts the engine added with B4: both sides replaced the same rows or paragraphs (each option
 * shows the lines it writes, never typed), and both sides changed one item (a name, a note, a
 * footer) differently.
 */
import { fireEvent, render, screen } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import type { MergeConflict } from '../../src/shared/api/engine';
import { ConflictCard } from '../../src/web/pages/merge/ConflictCard';

const ROWS: MergeConflict = {
  id: 'rowreplace|Rent Roll|4|6',
  kind: 'row-replace',
  sheet: 'Rent Roll',
  location: '4:6',
  description:
    'Both Main and this draft replaced rows 4 to 6, differently. Only one version can stay.',
  base: { exists: true, text: 'Row 4: Unit 101 · 1,200\nRow 5: Unit 102 · 1,150' },
  main: { exists: true, text: 'Row 4: Unit 101A · 1,250' },
  branch: { exists: true, text: 'Row 4: Unit 101 · 1,300\nRow 5: Unit 103 · 900' },
  options: [
    { key: 'main', label: 'Keep Main’s rows', lines: ['Row 4: Unit 101A · 1,250'] },
    {
      key: 'branch',
      label: 'Use the draft’s rows',
      lines: ['Row 4: Unit 101 · 1,300', 'Row 5: Unit 103 · 900'],
    },
  ],
  allowCustom: false,
};

const FOOTER: MergeConflict = {
  id: 'item|footer:1:default',
  kind: 'item',
  sheet: '',
  location: 'footer:1:default',
  label: 'Footer, section 1',
  description: 'Both sides changed the footer Footer, section 1 differently.',
  base: { exists: true, text: 'Draft for discussion' },
  main: { exists: true, text: 'Final for signing' },
  branch: { exists: true, text: 'Draft for the lender' },
  options: [
    { key: 'main', label: 'Keep Main’s' },
    { key: 'branch', label: 'Take the draft’s' },
    { key: 'base', label: 'Keep it as it was' },
  ],
  allowCustom: false,
};

function card(conflict: MergeConflict, choice?: string): string[] {
  const chosen: string[] = [];
  render(
    <ConflictCard
      conflict={conflict}
      number={1}
      choice={choice}
      customText=""
      onChoose={(key) => chosen.push(key)}
      onCustom={() => undefined}
    />,
  );
  return chosen;
}

describe('a replace conflict', () => {
  it('shows each side’s lines as a block to pick, and nothing to type', () => {
    const chosen = card(ROWS);
    const draft = screen.getByRole('button', { name: /Use the draft’s rows/ });
    // inside the button, lines are spans shown as lines (a button holds no list)
    expect([...draft.querySelectorAll('.row-line')].map((line) => line.textContent)).toEqual([
      'Row 4: Unit 101 · 1,300',
      'Row 5: Unit 103 · 900',
    ]);
    expect(screen.getByRole('button', { name: /Keep Main’s rows/ }).textContent).toContain(
      'Unit 101A',
    );
    expect(screen.queryByTestId('custom-input')).toBeNull();
    fireEvent.click(draft);
    expect(chosen).toEqual(['branch']);
  });

  it('marks the side picked', () => {
    card(ROWS, 'main');
    expect(
      screen.getByRole('button', { name: /Keep Main’s rows/ }).getAttribute('aria-pressed'),
    ).toBe('true');
  });
});

describe('an item conflict', () => {
  it('shows each side against the starting point with the changed words marked', () => {
    const chosen = card(FOOTER);
    const row = screen.getByTestId('item-conflict');
    expect(row.textContent).toContain('Footer, section 1');
    expect([...row.querySelectorAll('ins')].map((i) => i.textContent)).toEqual([
      'Final',
      'signing',
      'the lender',
    ]);
    fireEvent.click(screen.getByTestId('option-base'));
    expect(chosen).toEqual(['base']);
  });
});
