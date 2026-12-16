// @vitest-environment jsdom
/**
 * A link to a place further up or down the page (the merge footer's "see them at the top", "see
 * the list") lands there in view, clear of the sticky top bar, and takes the focus with it, so a
 * keyboard or screen reader carries on from what it points at rather than from the footer.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { fireEvent, render, screen } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import { Notices } from '../../src/web/components/Notices';
import { MergeFooter, NOTICES_ID, NOT_CARRIED_ID } from '../../src/web/pages/merge/MergeFooter';

function page(): void {
  render(
    <>
      <Notices notices={['Rows were lined up by position.']} id={NOTICES_ID} />
      <div id={NOT_CARRIED_ID} tabIndex={-1}>
        Not carried
      </div>
      <MergeFooter
        decided={1}
        total={1}
        note=""
        noticeCount={1}
        notCarriedCount={3}
        waiting={false}
        heldWhy=""
        canMerge
        busy={false}
        stillWorking={false}
        onMerge={() => undefined}
      />
    </>,
  );
}

describe('a link to a place on the same page', () => {
  it.each([
    ['footer-notices', NOTICES_ID],
    ['footer-not-carried', NOT_CARRIED_ID],
  ])('%s: moves the focus to what it points at', (line, target) => {
    page();
    const link = screen.getByTestId(line).querySelector('a');
    if (!link) throw new Error('no link');
    fireEvent.click(link);
    expect(document.activeElement?.id).toBe(target);
  });

  it('lands below the sticky top bar: every such place keeps clear of it', () => {
    const css = readFileSync(path.join(__dirname, '../../src/web/styles/layout.css'), 'utf8');
    const rule = /\[id\]\[tabindex='-1'\]\s*\{([^}]*)\}/.exec(css)?.[1] ?? '';
    expect(rule).toMatch(/scroll-margin-top:\s*calc\(var\(--topbar-height\)/);
    expect(css).toMatch(/\.topbar\s*\{[^}]*height:\s*var\(--topbar-height\)/);
  });
});
