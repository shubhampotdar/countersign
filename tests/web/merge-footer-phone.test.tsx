// @vitest-environment jsdom
/**
 * The merge page's footer on a phone. On a wide screen it stays in view at the bottom; on a phone
 * a footer that sticks would cover the page, and its note squeezed beside the button would read
 * one word to a line. There it sits at the end of the page, and its note takes the full width
 * above the button. (The browser suite measures the real layout at 375 px.)
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { render, screen } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import { MergeFooter } from '../../src/web/pages/merge/MergeFooter';

const NOTE =
  'The check “Nothing is lost in writing” failed when merged: the merge kept one side’s version.';

function footer(): HTMLElement {
  render(
    <MergeFooter
      decided={1}
      total={1}
      note={NOTE}
      noticeCount={0}
      notCarriedCount={null}
      canMerge={false}
      busy={false}
      stillWorking={false}
      onMerge={() => undefined}
    />,
  );
  return screen.getByTestId('merge-footer');
}

/** The rules inside the phone-width block of a stylesheet. */
function phoneRules(file: string): string {
  const css = readFileSync(path.join(__dirname, '../../src/web/styles', file), 'utf8');
  const start = css.indexOf('@media (max-width: 640px)');
  expect(start).toBeGreaterThan(-1);
  return css.slice(start);
}

describe('the merge footer on a phone', () => {
  it('sticks by its class, which a phone can undo, not by an inline style it cannot', () => {
    const at = footer();
    expect(at.classList.contains('merge-footer')).toBe(true);
    expect(at.style.position).toBe('');
  });

  it('on a phone: not sticky, and its note on a line of its own above the button', () => {
    expect(screen.queryByTestId('merge-note')).toBeNull();
    const at = footer();
    const note = screen.getByTestId('merge-note');
    expect(note.textContent).toBe(NOTE);
    expect(at.contains(note)).toBe(true);
    const phone = phoneRules('tablet.css');
    expect(phone).toMatch(/\.merge-footer\s*\{[^}]*position:\s*static/);
    expect(phone).toMatch(/\.row > \.merge-note\s*\{[^}]*flex-basis:\s*100%/);
  });
});
