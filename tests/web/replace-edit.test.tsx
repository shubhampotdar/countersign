// @vitest-environment jsdom
/**
 * A row replaced on one side and edited on the other ('row-replace-edit'), read from the engine's
 * own fixture so the page and the engine cannot drift apart. Every option of a replace conflict
 * shows exactly the lines it writes (its `lines`), whatever its key, so "Keep both rows" shows
 * both, in the order they will stand.
 */
import { fireEvent, render, screen } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import type { MergeConflict } from '../../src/shared/api/engine';
import { ConflictCard } from '../../src/web/pages/merge/ConflictCard';
import { resolutionText } from '../../src/web/components/timeline/resolutions';
import { conflictTitle } from '../../src/web/pages/merge/conflict-kinds';
import fixture from '../engine/fixtures/row-replace-edit/conflicts.json';

const both = Object.values(fixture) as MergeConflict[][];
const DRAFT_REPLACED = both[0][0];
const MAIN_REPLACED = both[1][0];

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

/** The lines an option shows, each without the row number it is shown with. */
function linesIn(button: HTMLElement): (string | null)[] {
  // a line of rows is a list item, or inside a button a span (a button holds no list)
  return [...button.querySelectorAll('.row-line')].map(
    (line) => line.textContent?.replace(/^Row \d+: /, '') ?? null,
  );
}

describe('a row replaced on one side, edited on the other', () => {
  it('has a heading of its own', () => {
    expect(conflictTitle({ kind: 'row-replace-edit' })).toBe(
      'Row replaced on one side, edited on the other',
    );
  });

  it.each([
    ['the draft replaced it', DRAFT_REPLACED],
    ['Main replaced it', MAIN_REPLACED],
  ])('%s: each option shows exactly the lines it writes, in the engine’s order', (_, conflict) => {
    card(conflict);
    const buttons = conflict.options.map((option) => screen.getByTestId(`option-${option.key}`));
    expect(buttons.map((b) => b.querySelector('.bold')?.textContent)).toEqual(
      conflict.options.map((option) => option.label),
    );
    for (const [i, option] of conflict.options.entries()) {
      expect(linesIn(buttons[i])).toEqual(option.lines);
    }
    expect(screen.queryByTestId('custom-input')).toBeNull();
  });

  it('“Keep both rows” shows Main’s row, then the draft’s, and is picked like any side', () => {
    const chosen = card(DRAFT_REPLACED);
    const keepBoth = screen.getByRole('button', { name: /Keep both rows/ });
    expect(linesIn(keepBoth)).toEqual(['Rent · 1100', 'Rent, indexed · 1030']);
    fireEvent.click(keepBoth);
    expect(chosen).toEqual(['both']);
  });

  it('marks the option picked', () => {
    card(DRAFT_REPLACED, 'both');
    expect(
      screen.getByRole('button', { name: /Keep both rows/ }).getAttribute('aria-pressed'),
    ).toBe('true');
  });
});

describe('a replace option that does not say what it writes', () => {
  const unsaid: MergeConflict = {
    ...DRAFT_REPLACED,
    options: DRAFT_REPLACED.options.map((option) =>
      option.key === 'both' ? { key: option.key, label: option.label } : option,
    ),
  };

  it('is not offered, and the card says why', () => {
    card(unsaid);
    expect(screen.queryByTestId('option-both')).toBeNull();
    expect(screen.getByTestId('option-branch')).not.toBeNull();
    expect(screen.getByTestId('replace-unshown').textContent).toBe(
      'One more choice, “Keep both rows”, is not offered here: this page cannot show what it would write.',
    );
  });
});

describe('a side that only deleted', () => {
  it('says its option writes nothing', () => {
    const deleted: MergeConflict = {
      ...DRAFT_REPLACED,
      options: [
        { key: 'branch', label: 'Use the draft’s rows', lines: [] },
        { key: 'main', label: 'Use Main’s row', lines: ['Rent · 1100'] },
      ],
    };
    card(deleted);
    expect(screen.getByTestId('option-branch').textContent).toContain(
      'Nothing: this side only deleted them.',
    );
  });
});

describe('the decision in the activity log and the evidence record', () => {
  it('reads “kept both”, never the bare key', () => {
    expect(resolutionText('both')).toBe('kept both');
  });
});
