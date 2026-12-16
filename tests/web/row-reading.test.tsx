// @vitest-environment jsdom
/**
 * One side's rows read two ways about equally (inputs pasted a row up, or a row deleted and one
 * added) and the other side changed one of them ('row-reading'). It is decided by choosing where the
 * edit lands, never by typing: each option says where, and lists the side's rows it lands among.
 */
import { fireEvent, render, screen } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import type { MergeConflict } from '../../src/shared/api/engine';
import { ConflictCard } from '../../src/web/pages/merge/ConflictCard';
import { choicesText, resolutionText } from '../../src/web/components/timeline/resolutions';
import { conflictTitle } from '../../src/web/pages/merge/conflict-kinds';
import { decideWords, takesTypedValue } from '../../src/web/pages/merge/typed-value';
import type { EvidenceConflict } from '../../src/shared/api/evidence';
import { Conflicts } from '../../src/web/pages/evidence/Conflicts';

const BASE_ROWS = ['4 · 8', '7 · 14', '2 · 4', '9 · 18', '5 · 10'];
const DRAFT_ROWS = ['4 · 8', '7 · 14', '2 · =A4*3', '9 · 18', '5 · 10'];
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
  base: { exists: true, text: BASE_ROWS.join('\n') },
  main: { exists: true, text: MAIN_ROWS.join('\n') },
  branch: { exists: true, text: DRAFT_ROWS.join('\n') },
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
      'One side’s rows read two ways; the other side changed one of them',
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
      expect(rowsOf(button)).toEqual(
        (option.lines ?? []).map((line, i) => expect.stringContaining(`Row ${i + 2}: ${line}`)),
      );
    }
    expect(screen.queryByTestId('custom-input')).toBeNull();
    fireEvent.click(screen.getByTestId('option-stay'));
    expect(chosen).toEqual(['stay']);
  });

  it('shows rows as rows: one a line, each with its row number, the ones replaced too', () => {
    card();
    expect(rowsOf(screen.getByTestId('replaced-rows'))).toEqual([
      'Row 2: 4 · 8',
      'Row 3: 7 · 14',
      'Row 4: 2 · 4',
      'Row 5: 9 · 18',
      'Row 6: 5 · 10',
    ]);
    expect(rowsOf(screen.getByTestId('option-follow'))[0]).toBe('Row 2: 7 · 14');
  });

  it('marks the row each choice writes the edit to', () => {
    card();
    expect(written('follow')).toEqual(['Row 3: 2 · =A3*3 (the edit goes here)']);
    expect(written('stay')).toEqual(['Row 4: 9 · =A4*3 (the edit goes here)']);
  });

  it('its decision reads in words in the activity and the evidence, never as its key', () => {
    expect(resolutionText('follow')).toBe('moved the edit with its record');
    expect(resolutionText('stay')).toBe('kept the edit on its row');
    expect(choicesText({ follow: 2, stay: 1 })).toBe(
      '2 moved the edit with its record, 1 kept the edit on its row',
    );
  });
});

/** The lines an element shows: list items, or inside a choice's button spans shown as lines. */
function rowsOf(element: HTMLElement): (string | null)[] {
  return [...element.querySelectorAll('.row-line')].map((line) => line.textContent);
}

/** The lines an option marks as where it writes the edit. */
function written(key: string): (string | null)[] {
  return [...screen.getByTestId(`option-${key}`).querySelectorAll('[data-written]')].map(
    (li) => li.textContent,
  );
}

/** The lines a table cell shows. */
function lines(cell: Element): (string | null)[] {
  return [...cell.querySelectorAll('li')].map((li) => li.textContent);
}

describe('in the evidence record', () => {
  it('each side’s rows are rows, numbered, never run together', () => {
    const decided: EvidenceConflict = {
      id: READING.id,
      kind: 'row-reading',
      location: READING.location,
      label: null,
      problem: READING.description,
      startingPoint: BASE_ROWS.join('\n'),
      main: MAIN_ROWS.join('\n'),
      draft: DRAFT_ROWS.join('\n'),
      decision: 'follow',
      decidedBy: { id: 'priya', name: 'Priya', title: 'Analyst' },
      decidedAt: '2026-12-16T10:00:00.000Z',
    };
    render(<Conflicts conflicts={[decided]} status="merged" cut={undefined} requestId="5" />);
    const row = screen.getByTestId('evidence-conflicts').querySelector('tbody tr');
    if (!row) throw new Error('no row');
    const cells = row.querySelectorAll('td');
    expect(lines(cells[3])).toEqual(MAIN_ROWS.map((line, i) => `Row ${i + 2}: ${line}`));
    expect(lines(cells[2])[0]).toBe('Row 2: 4 · 8');
    expect(cells[5].textContent).toContain('moved the edit with its record');
  });
});

/** Rows as the engine numbers them, from `first`. */
function numbered(rows: readonly string[], first: number): string[] {
  return rows.map((row, i) => `Row ${first + i}: ${row}`);
}

describe('when the engine numbers each option’s lines itself (“Row N: ”, the side’s own rows)', () => {
  const NUMBERED: MergeConflict = {
    ...READING,
    options: READING.options?.map((option) => ({
      ...option,
      lines: numbered(option.lines ?? [], option.key === 'follow' ? 2 : 3),
    })),
  };

  it('shows its numbers once, as it gives them, and still marks the row the edit goes to', () => {
    render(
      <ConflictCard
        conflict={NUMBERED}
        number={1}
        choice={undefined}
        customText=""
        onChoose={() => undefined}
        onCustom={() => undefined}
      />,
    );
    expect(rowsOf(screen.getByTestId('option-follow'))[0]).toBe('Row 2: 7 · 14');
    expect(rowsOf(screen.getByTestId('option-stay'))[0]).toBe('Row 3: 7 · 14');
    expect(written('follow')).toEqual(['Row 3: 2 · =A3*3 (the edit goes here)']);
    expect(written('stay')).toEqual(['Row 5: 9 · =A4*3 (the edit goes here)']);
  });
});

describe('read out by a screen reader', () => {
  it('each option’s rows are in its name, each with its number and a space, the edit’s row said', () => {
    card();
    const said =
      'Row 2: 7 · 14 Row 3: 2 · =A3*3 (the edit goes here) Row 4: 9 · 18 Row 5: 5 · 10 Row 6: 1 · 2';
    // the name a screen reader reads for the button, as the accessibility tree computes it
    const option = screen.getByRole('button', { name: (name) => name.includes(said) });
    expect(option.getAttribute('data-testid')).toBe('option-follow');
  });

  it('an option is a button of words only: no list inside it (a button holds phrasing content)', () => {
    card();
    const option = screen.getByTestId('option-follow');
    expect(option.querySelector('ul, ol, li, div, p')).toBeNull();
  });
});

/** The conflict for rows `first`–`first + 4`, its draft editing the third of them. */
function block(first: number): MergeConflict {
  return {
    ...READING,
    id: `rowreading|Sheet1|${first}|${first + 4}|main|shift`,
    location: `Rows ${first}–${first + 4} (at the starting point)`,
  };
}

describe('three blocks of rows read two ways on one sheet', () => {
  const BLOCKS = [block(2), block(12), block(22)];

  it('each card numbers its own rows from where its block starts, and marks its own edit’s row', () => {
    render(
      <>
        {BLOCKS.map((conflict, i) => (
          <ConflictCard
            key={conflict.id}
            conflict={conflict}
            number={i + 1}
            choice={undefined}
            customText=""
            onChoose={() => undefined}
            onCustom={() => undefined}
          />
        ))}
      </>,
    );
    const follows = screen.getAllByTestId('option-follow');
    expect(follows.map((option) => rowsOf(option)[0])).toEqual([
      'Row 2: 7 · 14',
      'Row 12: 7 · 14',
      'Row 22: 7 · 14',
    ]);
    expect(
      follows.map((option) => option.querySelector('[data-written]')?.textContent ?? null),
    ).toEqual([
      'Row 3: 2 · =A3*3 (the edit goes here)',
      'Row 13: 2 · =A3*3 (the edit goes here)',
      'Row 23: 2 · =A3*3 (the edit goes here)',
    ]);
  });

  it('a choice in one card decides that block only', () => {
    const chosen: string[] = [];
    render(
      <>
        {BLOCKS.map((conflict, i) => (
          <ConflictCard
            key={conflict.id}
            conflict={conflict}
            number={i + 1}
            choice={undefined}
            customText=""
            onChoose={(key) => chosen.push(`${conflict.id}=${key}`)}
            onCustom={() => undefined}
          />
        ))}
      </>,
    );
    fireEvent.click(screen.getAllByTestId('option-stay')[1]);
    expect(chosen).toEqual([`${BLOCKS[1].id}=stay`]);
  });
});
