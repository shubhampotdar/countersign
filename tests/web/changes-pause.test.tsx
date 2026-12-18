// @vitest-environment jsdom
/**
 * The Changes tab refused for asking too often (429, eighteenth web look, should 2): it said "Try
 * again in 40 seconds" for ever, with nothing to press and Approve held. It now counts down the
 * server's Retry-After, asks again by itself when the time is up, and offers Try again meanwhile.
 */
import { fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it, vi } from 'vitest';
import { App } from '../../src/web/App';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import { INSTANCE, PRIYA } from './instances';
import { passTime, until } from './page-clock';

const DIFF = '/change-requests/5/diff';
const COMPARED = {
  kind: 'refused',
  fileKind: 'docx',
  refusal: { kind: 'too_large', message: 'Version 1 is too large to compare.' },
  from: crFixture.base,
  to: crFixture.head,
  outputs: null,
  threads: [],
  threadsNextCursor: null,
  users: crFixture.users,
};

/** The comparison is refused with 429 (Retry-After 3 s) `refusals` times, then given. */
function open(refusals: number): FakeCall[] {
  vi.useFakeTimers();
  let asked = 0;
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/change-requests/5': crFixture,
    [DIFF]: () =>
      asked++ < refusals
        ? Response.json(
            { error: 'Too many comparisons; try again shortly.', code: 'rate_limited' },
            { status: 429, headers: { 'retry-after': '3' } },
          )
        : COMPARED,
    '/change-requests/5/threads': { items: [], nextCursor: null, users: {} },
    '/drafts/5/versions?limit=1': { items: [crFixture.head], nextCursor: null, users: {} },
  });
  render(
    <MemoryRouter initialEntries={['/cr/5/changes']}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  return api.calls;
}

const asks = (calls: FakeCall[]): number => calls.filter((c) => c.path === DIFF).length;
const paused = (): string => screen.queryByTestId('changes-paused')?.textContent ?? '';

describe('the Changes tab refused for asking too often', () => {
  it('counts down, then asks again by itself and shows the comparison', async () => {
    const calls = open(1);
    await until(() => paused() !== '');
    expect(paused()).toContain('Asking again in 3 seconds');
    await passTime(1000);
    expect(paused()).toContain('Asking again in 2 seconds');
    expect(asks(calls)).toBe(1);
    await passTime(2000);
    await until(() => screen.queryByTestId('changes-refused') !== null);
    expect(asks(calls)).toBe(2);
    vi.useRealTimers();
  });

  it('offers Try again meanwhile', async () => {
    const calls = open(1);
    await until(() => paused() !== '');
    fireEvent.click(screen.getByRole('button', { name: 'Try again' }));
    await until(() => screen.queryByTestId('changes-refused') !== null);
    expect(asks(calls)).toBe(2);
    vi.useRealTimers();
  });
});
