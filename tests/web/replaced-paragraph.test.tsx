// @vitest-environment jsdom
/**
 * A paragraph one side rewrote heavily and the other edited: where the engine reads the rewrite as
 * the paragraph deleted and a new one put in its place, the card said only "deleted", and the new
 * wording was nowhere (round seventeen, must 3). The deleting side's replacement (`replacedWith`)
 * is shown with it, and each option's paragraphs (`lines`) are shown as what it writes there.
 */
import { render, screen, within } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import type { MergeConflict } from '../../src/shared/api/engine';
import { asRebaseShown } from '../../src/web/pages/editor/rebase-words';
import { ConflictCard } from '../../src/web/pages/merge/ConflictCard';

const OLD = 'The tenant pays rent monthly.';
const EDITED = 'The tenant pays rent monthly, in advance.';
const SARAH = 'Rent is due quarterly, by bank transfer, on the first working day.';

const base: MergeConflict = {
  id: 'paradel|3',
  kind: 'paragraph-delete-edit',
  sheet: 'Document',
  location: 'Paragraph 4 (at the starting point)',
  description: 'Main replaced this paragraph with new wording, but this draft edited it.',
  base: { exists: true, text: OLD },
  main: { exists: false, text: 'Paragraph deleted' },
  branch: { exists: true, text: EDITED },
  options: [
    { key: 'delete', label: 'Delete the paragraph', lines: [SARAH] },
    { key: 'keep', label: 'Keep it with the draft’s edits', lines: [EDITED, SARAH] },
  ],
  allowCustom: false,
};
// the engine's proposed field, read by the card as given (Track C)
const replaced = { ...base, main: { ...base.main, replacedWith: [SARAH] } } as MergeConflict;

function show(conflict: MergeConflict): HTMLElement {
  render(
    <ConflictCard
      conflict={conflict}
      number={1}
      choice={undefined}
      customText=""
      onChoose={() => undefined}
      onCustom={() => undefined}
    />,
  );
  return screen.getByTestId('conflict');
}

describe('a paragraph deleted and replaced on one side, edited on the other', () => {
  it('the deleting side shows what replaced it', () => {
    const card = show(replaced);
    const main = within(card).getByTestId('choose-main');
    expect(main.textContent).toContain('Replaced this paragraph with:');
    expect(main.textContent).toContain(SARAH);
    expect(main.textContent).not.toContain('Paragraph deleted');
  });

  it('each option says the paragraphs it writes there: keeping it writes both', () => {
    const card = show(replaced);
    const keep = within(card).getByTestId('option-lines-keep');
    expect(keep.textContent).toContain(EDITED);
    expect(keep.textContent).toContain(SARAH);
    expect(within(card).getByTestId('option-lines-delete').textContent).toContain(SARAH);
  });

  it('put on a newer version: said as that version, the replacement shown the same', () => {
    const card = show(asRebaseShown(replaced, 'draft version 4'));
    expect(within(card).getByTestId('conflict-body').textContent).toContain(
      'Draft version 4 replaced this paragraph with new wording, but your edits edited it.',
    );
    expect(within(card).getByTestId('choose-main').textContent).toContain(SARAH);
  });

  it('with no replacement, a deletion is said as before', () => {
    const card = show({ ...base, options: base.options.map(({ key, label }) => ({ key, label })) });
    expect(within(card).getByTestId('choose-main').textContent).toContain('Paragraph deleted');
    expect(within(card).queryByTestId('option-lines-keep')).toBeNull();
  });
});
