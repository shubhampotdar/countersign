// @vitest-environment jsdom
/**
 * Both sides added a sheet with the same name ('sheet-add-add'). The engine may offer a third
 * choice, 'both', that keeps the draft's sheet under another name. The conflict is built by the
 * engine's own function, so the page and the engine cannot drift apart.
 */
import { fireEvent, render, screen } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import { sheetAddAddConflict } from '../../src/engine/xlsx/conflicts';
import { ConflictCard } from '../../src/web/pages/merge/ConflictCard';
import { resolutionText } from '../../src/web/components/timeline/resolutions';
import type { MergeConflict } from '../../src/shared/api/engine';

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

describe('a sheet both sides added', () => {
  it('offers keeping both, under the names each will have, and is picked like any choice', () => {
    const chosen = card(sheetAddAddConflict('S2', 'S2 (2)'));
    const keepBoth = screen.getByTestId('option-both');
    expect(keepBoth.textContent).toContain('Keep both: Main’s as “S2”, the draft’s as “S2 (2)”');
    fireEvent.click(keepBoth);
    expect(chosen).toEqual(['both']);
  });

  it('marks keeping both when it is the decision', () => {
    card(sheetAddAddConflict('S2', 'S2 (2)'), 'both');
    expect(screen.getByTestId('option-both').getAttribute('aria-pressed')).toBe('true');
    expect(screen.getByTestId('option-main').getAttribute('aria-pressed')).toBe('false');
  });

  it('offers only one sheet or the other when the engine gives no second name', () => {
    card(sheetAddAddConflict('S2'));
    expect(screen.queryByTestId('option-both')).toBeNull();
    expect(screen.getByTestId('option-main')).not.toBeNull();
    expect(screen.getByTestId('option-branch')).not.toBeNull();
  });

  it('reads “kept both” in the activity log and the evidence record', () => {
    expect(resolutionText('both')).toBe('kept both');
  });
});
