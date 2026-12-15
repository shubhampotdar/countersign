// @vitest-environment jsdom
/**
 * "Cannot tell" is said once, where the act was, in words true for that act: it names the act,
 * and says what is still on the page only where the person entered something there (a merge
 * button pressed entered nothing). The request layer's own words promise nothing about the page:
 * they reach acts of every kind.
 */
import { render, screen } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import { CANNOT_TELL } from '../../src/web/api/client';
import { AttemptNotice } from '../../src/web/components/AttemptNotice';

const UNKNOWN = { state: 'unknown', words: CANNOT_TELL } as const;

function notice(what: string, kept?: string): string {
  render(
    <AttemptNotice
      outcome={UNKNOWN}
      onCheckAgain={() => undefined}
      onClear={() => undefined}
      what={what}
      kept={kept}
      testId="t"
    />,
  );
  return screen.getByTestId('t-unknown').textContent ?? '';
}

describe('cannot tell, said for the act', () => {
  it('a merge entered nothing: named, and nothing about entered text', () => {
    const said = notice('merge');
    expect(said).toContain('whether your merge went through');
    expect(said).not.toMatch(/entered|typed|still on this page|still here/);
  });

  it('an upload says what is still here', () => {
    const said = notice('upload', 'The file you chose is still here.');
    expect(said).toContain('whether your upload went through');
    expect(said).toContain('The file you chose is still here.');
  });

  it('other words (the session ended while asking) are said as they are', () => {
    render(
      <AttemptNotice
        outcome={{ state: 'unknown', words: 'Your session has ended.' }}
        onCheckAgain={() => undefined}
        onClear={() => undefined}
        what="merge"
        testId="s"
      />,
    );
    expect(screen.getByTestId('s-unknown').textContent).toContain('Your session has ended.');
  });

  it('the request layer’s own words name no entered text', () => {
    expect(CANNOT_TELL).not.toMatch(/entered|typed|still on this page/);
  });
});
