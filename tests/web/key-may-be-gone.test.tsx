// @vitest-environment jsdom
/**
 * The server lets a key go after IDEMPOTENCY_HOURS, and then answers "none" for it, as for a key
 * never sent. So "none" means "nothing was written" only while the key is younger than that; for a
 * key that could have been let go it means "cannot tell", said as such, with where to look before
 * sending again: never "nothing was done".
 *
 * Even for a young key, "none" means "not made so far": the write may still be on its way. So the
 * page says so, never "nothing was done", and sending again uses the same key, which the server
 * makes once however many times it arrives.
 */
import { act, render, renderHook, screen, waitFor } from '@testing-library/react';
import { useState, type ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { IDEMPOTENCY_HOURS } from '../../src/shared/api/common';
import { ApiError, MAY_BE_FORGOTTEN, NOT_MADE, untilKnown } from '../../src/web/api/client';
import { useKeyedAttempt } from '../../src/web/api/keyed-attempt';
import { keepFor } from '../../src/web/kept';
import { freshTab, reloadTab } from './storage-modes';
import { AttemptNotice } from '../../src/web/components/AttemptNotice';

const HOUR = 60 * 60 * 1000;

afterEach(() => {
  vi.unstubAllGlobals();
});

function answerNone(): void {
  vi.stubGlobal(
    'fetch',
    vi.fn(() => Promise.resolve(Response.json({ state: 'none' }))),
  );
}

describe('"none" from the key status', () => {
  it('for a key sent just now: nothing was written', async () => {
    answerNone();
    await expect(untilKnown('k', { budgetMs: 10_000, sentAt: Date.now() })).rejects.toMatchObject({
      reason: 'not-made',
      message: NOT_MADE,
    });
  });

  it('for a key the server may have let go: cannot tell', async () => {
    answerNone();
    const sentAt = Date.now() - IDEMPOTENCY_HOURS * HOUR;
    await expect(untilKnown('k', { budgetMs: 10_000, sentAt })).rejects.toMatchObject({
      reason: 'outcome-unknown',
      message: MAY_BE_FORGOTTEN,
    });
  });

  it('for a key close to that age, with the clocks a little apart: cannot tell', async () => {
    answerNone();
    const sentAt = Date.now() - (IDEMPOTENCY_HOURS - 0.5) * HOUR;
    await expect(untilKnown('k', { budgetMs: 10_000, sentAt })).rejects.toMatchObject({
      reason: 'outcome-unknown',
    });
  });
});

describe('said on the page', () => {
  it('could not tell, never "nothing was done", with the versions to check', () => {
    render(
      <MemoryRouter>
        <AttemptNotice
          outcome={{ state: 'unknown', words: MAY_BE_FORGOTTEN }}
          onCheckAgain={() => undefined}
          onClear={() => undefined}
          what="upload"
          check={{ link: { words: 'See the draft’s versions', href: '#versions' } }}
          testId="u"
        />
      </MemoryRouter>,
    );
    const said = screen.getByTestId('u-unknown');
    expect(said.textContent).toContain('could not tell whether your upload went through');
    // the words point at the link beside them, not at another place
    expect(said.textContent).toContain('check what is there now before sending it again');
    expect(said.textContent).not.toContain('the file’s versions');
    expect(said.textContent).not.toMatch(/nothing was (done|changed|written)|did not go through/);
    expect(
      screen.getByRole('link', { name: 'See the draft’s versions' }).getAttribute('href'),
    ).toBe('#versions');
    // asking the server again would only say "none" again
    expect(screen.queryByTestId('u-check-again')).toBeNull();
  });
});

/** The attempt hook for one place, as a page opens it. */
function openAttempt() {
  return renderHook(() =>
    useKeyedAttempt(
      'test-attempt',
      (kept) => kept as { name: string },
      () => undefined,
    ),
  );
}

describe('"none" for a young key: not made so far', () => {
  it('is said as such, never "nothing was done", with sending again safe', () => {
    render(
      <AttemptNotice
        outcome={{ state: 'not-made' }}
        onCheckAgain={() => undefined}
        onClear={() => undefined}
        what="upload"
        testId="n"
      />,
    );
    const said = screen.getByTestId('n-not-made').textContent ?? '';
    expect(said).toContain('has not gone through so far');
    expect(said).toContain('made only once');
    expect(said).not.toMatch(/nothing was (done|changed|saved)/);
    expect(NOT_MADE).not.toMatch(/nothing was (done|changed|saved)/);
  });

  it('sending again uses the same key', () => {
    freshTab();
    keepFor('priya');
    const about = { name: 'Model.xlsx' };
    const same = (pending: { name: string }): boolean => pending.name === about.name;
    const { result } = renderHook(() =>
      useKeyedAttempt(
        'test-attempt',
        (kept) => kept as { name: string },
        () => undefined,
      ),
    );
    let first = '';
    act(() => {
      first = result.current.begin(about, same);
    });
    act(() => {
      result.current.failed(new ApiError(NOT_MADE, 'not-made', 0));
    });
    let again = '';
    act(() => {
      again = result.current.begin(about, same);
    });
    expect(again).toBe(first);
  });

  it('after a reload too: nothing said on opening, and the same key sent again', () => {
    freshTab();
    keepFor('priya');
    const about = { name: 'Model.xlsx' };
    const same = (pending: { name: string }): boolean => pending.name === about.name;
    const first = openAttempt();
    let key = '';
    act(() => {
      key = first.result.current.begin(about, same);
    });
    act(() => {
      first.result.current.failed(new ApiError(NOT_MADE, 'not-made', 0));
    });
    first.unmount();
    reloadTab();
    keepFor('priya');
    const again = openAttempt();
    expect(again.result.current.outcome).toEqual({ state: 'none' });
    expect(again.result.current.pending).toBeNull();
    let resent = '';
    act(() => {
      resent = again.result.current.begin(about, same);
    });
    expect(resent).toBe(key);
  });
});

/** A notice cleared by its own button, with the control that comes after it on the page. */
function Page(): ReactElement {
  const [gone, setGone] = useState(false);
  return (
    <>
      {gone ? null : (
        <AttemptNotice
          outcome={{ state: 'unknown', words: MAY_BE_FORGOTTEN }}
          onCheckAgain={() => undefined}
          onClear={() => setGone(true)}
          what="merge"
          check={{ look: 'the request’s page' }}
          testId="m"
        />
      )}
      <button type="button">Complete merge</button>
    </>
  );
}

describe('cleared once looked into', () => {
  it('“I have checked” clears the notice', () => {
    const onClear = vi.fn();
    render(
      <MemoryRouter>
        <AttemptNotice
          outcome={{ state: 'unknown', words: MAY_BE_FORGOTTEN }}
          onCheckAgain={() => undefined}
          onClear={onClear}
          what="upload"
          check={{ link: { words: 'See the draft’s versions', href: '#versions' } }}
          testId="u"
        />
      </MemoryRouter>,
    );
    screen.getByRole('button', { name: 'I have checked' }).click();
    expect(onClear).toHaveBeenCalledOnce();
  });

  it('“I have checked” leaves focus on what comes next, not on the page’s body', async () => {
    render(<Page />);
    const clear = screen.getByRole('button', { name: 'I have checked' });
    clear.focus();
    act(() => clear.click());
    await waitFor(() =>
      expect(document.activeElement).toBe(screen.getByRole('button', { name: 'Complete merge' })),
    );
  });

  it('with no link, the words name the place to look', () => {
    render(
      <MemoryRouter>
        <AttemptNotice
          outcome={{ state: 'unknown', words: MAY_BE_FORGOTTEN }}
          onCheckAgain={() => undefined}
          onClear={() => undefined}
          what="merge"
          check={{ look: 'the request’s page' }}
          testId="m"
        />
      </MemoryRouter>,
    );
    expect(screen.getByTestId('m-unknown').textContent).toContain(
      'check the request’s page before sending it again',
    );
  });
});
