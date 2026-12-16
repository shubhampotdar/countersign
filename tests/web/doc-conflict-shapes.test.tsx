// @vitest-environment jsdom
/**
 * The engine's newer paragraph conflicts (round seventeen), drawn by the card: a paragraph one side
 * rewrote where it stands and the other edited, both sides moving it to different places, and one
 * side moving and rewording it while the other edited it. Each is headed for what happened, and
 * only what the engine offers can be chosen: a move is decided by where, said by its options.
 */
import { fireEvent, render, screen, within } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import type { MergeConflict } from '../../src/shared/api/engine';
import { ConflictCard } from '../../src/web/pages/merge/ConflictCard';

const TEXT = 'The tenant pays rent monthly.';
const sides = {
  base: { exists: true, text: TEXT },
  main: { exists: true, text: TEXT },
  branch: { exists: true, text: TEXT },
};
const MOVE: MergeConflict = {
  id: 'paramove|3',
  kind: 'paragraph',
  sheet: 'Document',
  location: 'Paragraph 4 (at the starting point)',
  description:
    'Both Main and this draft moved this paragraph, to different places. Where should it go?',
  ...sides,
  options: [
    { key: 'main', label: 'Where Main moved it' },
    { key: 'branch', label: 'Where the draft moved it' },
  ],
  allowCustom: false,
};
const THREE = [
  { key: 'main', label: 'Use Main’s' },
  { key: 'branch', label: 'Use the draft’s' },
  { key: 'base', label: 'Keep the starting point' },
];
const REWRITE: MergeConflict = {
  ...MOVE,
  id: 'pararewrite|3|main',
  description: 'Main rewrote this paragraph, and this draft edited it.',
  main: { exists: true, text: 'Rent is due quarterly, by bank transfer.' },
  branch: { exists: true, text: 'The tenant pays rent monthly, in advance.' },
  options: THREE,
  allowCustom: true,
};
const MOVED_EDITED: MergeConflict = {
  ...REWRITE,
  id: 'paramoved|3',
  description:
    'Main moved this paragraph and edited it, and this draft edited it too, differently.',
};

function show(conflict: MergeConflict): string[] {
  const chosen: string[] = [];
  render(
    <ConflictCard
      conflict={conflict}
      number={1}
      choice={undefined}
      customText=""
      onChoose={(key) => chosen.push(key)}
      onCustom={() => undefined}
    />,
  );
  return chosen;
}

describe('both sides moved a paragraph to different places', () => {
  it('is headed as a move, and decided by where, in the options’ words', () => {
    const chosen = show(MOVE);
    const card = screen.getByTestId('conflict');
    expect(card.textContent).toContain('Both sides moved this paragraph, to different places');
    fireEvent.click(within(card).getByTestId('option-branch'));
    expect(within(card).getByTestId('option-main').textContent).toContain('Where Main moved it');
    expect(chosen).toEqual(['branch']);
  });

  it('the starting point, not offered, cannot be chosen', () => {
    const chosen = show(MOVE);
    fireEvent.click(screen.getByTestId('choose-base'));
    expect(chosen).toEqual([]);
    expect(screen.queryByTestId('option-base')).toBeNull();
  });
});

describe('a paragraph rewritten, or moved and reworded, on one side and edited on the other', () => {
  it('rewritten where it stands: headed so, each side’s wording chosen, or typed', () => {
    const chosen = show(REWRITE);
    const card = screen.getByTestId('conflict');
    expect(card.textContent).toContain('Paragraph rewritten on one side, edited on the other');
    expect(within(card).getByTestId('choose-main').textContent).toContain('quarterly');
    fireEvent.click(within(card).getByTestId('choose-base'));
    expect(chosen).toEqual(['base']);
    expect(within(card).getByTestId('custom-input')).toBeTruthy();
  });

  it('moved and reworded: headed so', () => {
    show(MOVED_EDITED);
    expect(screen.getByTestId('conflict').textContent).toContain(
      'Paragraph moved and edited on one side, edited differently on the other',
    );
  });
});
