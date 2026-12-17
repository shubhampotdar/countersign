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

// the engine names each destination by the paragraphs around it, in that side's document
const placed = (main: object, branch: object): MergeConflict => ({
  ...MOVE,
  options: [
    { key: 'main', label: 'Where Main moved it', place: main },
    { key: 'branch', label: 'Where the draft moved it', place: branch },
  ] as unknown as MergeConflict['options'],
});
const placeOf = (key: string): string | null =>
  screen.queryByTestId(`option-place-${key}`)?.textContent ?? null;

describe('where each side moved it (fourteenth web look, should 6)', () => {
  it('says which paragraphs each destination sits between', () => {
    show(
      placed(
        { after: '2. Rent.', before: '3. Deposit.' },
        { after: '7. Insurance.', before: '8. Notices.' },
      ),
    );
    expect(placeOf('main')).toBe('Between “2. Rent.” and “3. Deposit.”');
    expect(placeOf('branch')).toBe('Between “7. Insurance.” and “8. Notices.”');
    // the place is part of the option's name, so it is read with it
    expect(screen.getByRole('button', { name: /Where Main moved it.*2\. Rent\./ })).toBeTruthy();
    // drawn so it may wrap (conflicts.css)
    expect(screen.getByTestId('option-main').classList).toContain('cf-placed');
  });

  it('at the start or the end of the document, says so', () => {
    show(placed({ before: '1. Parties.' }, { after: '12. Signatures.' }));
    expect(placeOf('main')).toBe('At the start, before “1. Parties.”');
    expect(placeOf('branch')).toBe('At the end, after “12. Signatures.”');
  });

  it('without places (an older answer), shows the options’ words alone', () => {
    show(MOVE);
    expect(placeOf('main')).toBeNull();
    expect(screen.getByTestId('option-main').textContent).toContain('Where Main moved it');
    expect(screen.getByTestId('option-main').classList).not.toContain('cf-placed');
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

describe('a rewrite’s wordings (fourteenth web look, should 8)', () => {
  /** Main's rewrite as the server sends it: its word changes against the starting point */
  const WITH_CHANGES: MergeConflict = {
    ...REWRITE,
    main: {
      exists: true,
      text: 'Rent is due quarterly, by bank transfer.',
      detail: JSON.stringify([
        { op: 'del', text: 'The tenant pays rent monthly.' },
        { op: 'ins', text: 'Rent is due quarterly, by bank transfer.' },
      ]),
    },
  };

  it('shows each wording plain, to be read, with no struck-out words', () => {
    show(WITH_CHANGES);
    const main = screen.getByTestId('choose-main');
    expect(main.textContent).toContain('Rent is due quarterly, by bank transfer.');
    expect(main.querySelector('del')).toBeNull();
  });

  it('shows the word changes when asked, and plain again when asked', () => {
    show(WITH_CHANGES);
    const toggle = screen.getByRole('button', { name: 'Show changes' });
    expect(toggle.getAttribute('aria-pressed')).toBe('false');
    fireEvent.click(toggle);
    expect(screen.getByTestId('choose-main').querySelector('del')?.textContent).toBe(
      'The tenant pays rent monthly.',
    );
    expect(toggle.getAttribute('aria-pressed')).toBe('true');
    fireEvent.click(toggle);
    expect(screen.getByTestId('choose-main').querySelector('del')).toBeNull();
  });

  it('a paragraph both edited keeps its word changes, as before', () => {
    show({ ...WITH_CHANGES, id: 'para|3' });
    expect(screen.getByTestId('choose-main').querySelector('del')).not.toBeNull();
    expect(screen.queryByRole('button', { name: 'Show changes' })).toBeNull();
  });
});
