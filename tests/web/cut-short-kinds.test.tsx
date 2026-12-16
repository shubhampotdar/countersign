// @vitest-environment jsdom
/**
 * A conflict cut short is held until it is seen whole, whatever its kind, and the notice says what
 * there is to do with it in that kind's terms: a paragraph's wording, a cell's value, and for a
 * conflict decided only by choosing (rows read two ways), nothing to type at all.
 */
import { fireEvent, render, screen } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import type { MergeConflict, ShownConflict } from '../../src/shared/api/engine';
import { ConflictCard } from '../../src/web/pages/merge/ConflictCard';

const ROWS = ['4 · 8', '7 · 14', '2 · 4'];
const READING: MergeConflict = {
  id: 'rowreading|Sheet1|2|6|main|shift',
  kind: 'row-reading',
  sheet: 'Sheet1',
  location: 'Rows 2–6 (at the starting point)',
  description: 'Main either typed new values into rows 2–6 or deleted row 2 and added row 6.',
  base: { exists: true, text: ROWS.join('\n') },
  main: { exists: true, text: ROWS.join('\n') },
  branch: { exists: true, text: ROWS.join('\n') },
  options: [
    { key: 'follow', label: 'The draft’s B4 goes to row 3, with its record', lines: ROWS },
    { key: 'stay', label: 'The draft’s B4 stays on row 4', lines: ROWS },
  ],
  allowCustom: false,
};
const PARAGRAPH: MergeConflict = {
  id: 'para|2',
  kind: 'paragraph',
  sheet: 'Document',
  location: 'Paragraph 3',
  description: 'Main and this draft both changed this paragraph.',
  base: { exists: true, text: 'The rent is 100.' },
  main: { exists: true, text: 'The rent is 110 …' },
  branch: { exists: true, text: 'The rent is 120.' },
  options: [],
  allowCustom: true,
};

function show(conflict: ShownConflict, whole?: MergeConflict): { chosen: string[] } {
  const chosen: string[] = [];
  const asked: string[] = [];
  render(
    <ConflictCard
      conflict={conflict}
      whole={whole}
      onShowWhole={() => asked.push(conflict.id)}
      number={1}
      choice={undefined}
      customText=""
      onChoose={(key) => chosen.push(key)}
      onCustom={() => undefined}
    />,
  );
  return { chosen };
}

const cutShortSays = (): string => screen.getByTestId('conflict-cut-short').textContent ?? '';

describe('rows read two ways, cut short', () => {
  it('neither reading can be chosen until it is seen whole; nothing is said of typing', () => {
    const { chosen } = show({ ...READING, clipped: true });
    fireEvent.click(screen.getByTestId('option-follow'));
    expect(chosen).toEqual([]);
    expect(screen.getByTestId('option-follow').getAttribute('aria-disabled')).toBe('true');
    expect(cutShortSays()).toContain('See it whole before you choose.');
    expect(cutShortSays()).not.toMatch(/type|value/);
  });

  it('seen whole, a reading is chosen', () => {
    const { chosen } = show({ ...READING, clipped: true }, READING);
    expect(screen.queryByTestId('conflict-cut-short')).toBeNull();
    fireEvent.click(screen.getByTestId('option-stay'));
    expect(chosen).toEqual(['stay']);
  });
});

describe('a paragraph cut short', () => {
  it('is said in a document’s terms: its wording, not a value', () => {
    show({ ...PARAGRAPH, clipped: true });
    expect(cutShortSays()).toContain('before you choose or type its final wording');
    expect(cutShortSays()).not.toContain('value');
  });
});
