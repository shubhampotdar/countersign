// @vitest-environment jsdom
/**
 * One side's rows read two ways about equally (inputs pasted a row up, or a row deleted and one
 * added) and the other side edited one of them ('row-reading'). It is decided by choosing where the
 * edit lands, never by typing: each option says where, and lists the side's rows it lands among.
 */
import { fireEvent, render, screen, within } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import type { MergeConflict } from '../../src/shared/api/engine';
import { ConflictCard } from '../../src/web/pages/merge/ConflictCard';
import { choicesText, resolutionText } from '../../src/web/components/timeline/resolutions';
import { conflictTitle } from '../../src/web/pages/merge/conflict-kinds';
import { decideWords, takesTypedValue } from '../../src/web/pages/merge/typed-value';

const MAIN_ROWS = ['7 · 14', '2 · 4', '9 · 18', '5 · 10', '1 · 2'];
// each option lists the rows as it writes them, the draft's formula on the row it lands on
const FOLLOW_ROWS = ['7 · 14', '2 · =A3*3', '9 · 18', '5 · 10', '1 · 2'];
const STAY_ROWS = ['7 · 14', '2 · 4', '9 · =A4*3', '5 · 10', '1 · 2'];

const READING: MergeConflict = {
  id: 'rowreading|Sheet1|2|6|main|shift',
  kind: 'row-reading',
  sheet: 'Sheet1',
  location: 'Rows 2–6 (at the starting point)',
  description:
    'Main either typed new values into rows 2–6 or deleted row 2 and added row 6; this draft edited row 4.',
  base: { exists: true, text: 'Item · Qty\n1 · 2\n2 · 4\n3 · 6' },
  main: { exists: true, text: MAIN_ROWS.join('\n') },
  branch: { exists: true, text: 'Item · Qty\n1 · 2\n2 · 4\n3 · 7' },
  options: [
    {
      key: 'follow',
      label:
        'Main deleted row 2 and added row 6: the draft’s B4 (=A4*3) goes to row 3, with its record (2 · 4)',
      lines: FOLLOW_ROWS,
    },
    {
      key: 'stay',
      label:
        'Main typed new values into rows 2–6: the draft’s B4 (=A4*3) stays on row 4, which now holds 9 · 18',
      lines: STAY_ROWS,
    },
  ],
  allowCustom: false,
};

function card(choice?: string): string[] {
  const chosen: string[] = [];
  render(
    <ConflictCard
      conflict={READING}
      number={1}
      choice={choice}
      customText=""
      onChoose={(key) => chosen.push(key)}
      onCustom={() => undefined}
    />,
  );
  return chosen;
}

describe('rows that read two ways, one of them edited on the other side', () => {
  it('has a heading of its own', () => {
    expect(conflictTitle({ kind: 'row-reading' })).toBe(
      'One side’s rows read two ways; the other side edited one of them',
    );
  });

  it('offers no typed value, even if a conflict of this kind said it could', () => {
    expect(takesTypedValue({ ...READING, allowCustom: true })).toBe(false);
    expect(decideWords([READING])).toBe('For each item below, choose which version to keep.');
  });

  it('each option says where the edit lands and lists the rows as that choice writes them', () => {
    const chosen = card();
    for (const option of READING.options) {
      const button = screen.getByTestId(`option-${option.key}`);
      expect(button.textContent).toContain(option.label);
      expect(
        within(button)
          .getAllByRole('listitem')
          .map((li) => li.textContent),
      ).toEqual(option.lines);
    }
    expect(screen.queryByTestId('custom-input')).toBeNull();
    fireEvent.click(screen.getByTestId('option-stay'));
    expect(chosen).toEqual(['stay']);
  });

  it('its decision reads in words in the activity and the evidence, never as its key', () => {
    expect(resolutionText('follow')).toBe('moved the edit with its record');
    expect(resolutionText('stay')).toBe('kept the edit on its row');
    expect(choicesText({ follow: 2, stay: 1 })).toBe(
      '2 moved the edit with its record, 1 kept the edit on its row',
    );
  });
});
