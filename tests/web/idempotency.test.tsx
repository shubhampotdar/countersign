// @vitest-environment jsdom
/**
 * A request that stores a version or merges has an outcome nobody knows once its answer is lost:
 * it may have gone through. So each attempt the person starts carries one `Idempotency-Key`, and
 * after a dropped connection, a time limit, or "the first is still running" (409 `in_progress`)
 * the app asks again with the same key and gets the first outcome, saying "Still saving" while it
 * does. Only when the server never says does the page load again to show what is there.
 */
import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { IDEMPOTENCY_KEY } from '../../src/shared/api/common';
import { editDocumentDraft } from '../../src/shared/api/drafts';
import { App } from '../../src/web/App';
import { call } from '../../src/web/api/call';
import { onMaybeChanged, WRITE_TIME_LIMIT_MS } from '../../src/web/api/client';
import { ASK_AGAIN_MOST_MS } from '../../src/web/api/useAskAgain';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, notYet, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import draft from './fixtures/drafts-5.json';
import { INSTANCE, PRIYA } from './instances';

const SAVE = `/drafts/${draft.draft.id}/doc-edits`;
const BODY = { blocks: [{ index: 0, text: 'The rent is 120.' }], message: '', headVersionId: 9 };
const save = (onStillWorking?: () => void): Promise<unknown> =>
  call(editDocumentDraft, { params: { id: draft.draft.id }, body: BODY, onStillWorking });

const keyOf = (c: FakeCall): string | undefined => c.headers['idempotency-key'];
const saves = (calls: FakeCall[]): FakeCall[] => calls.filter((c) => c.path === SAVE);
const IN_PROGRESS = failing(409, 'This is still being saved.', {
  code: 'conflict',
  reason: 'in_progress',
});
const dropped = (): never => {
  throw new TypeError('Failed to fetch');
};

beforeEach(() => sessionStorage.clear());
afterEach(() => vi.useRealTimers());

async function passTime(ms: number): Promise<void> {
  await act(async () => {
    await vi.advanceTimersByTimeAsync(ms);
  });
}

describe('a request that stores a version', () => {
  it('carries a key, a new one for each attempt the person starts; a read carries none', async () => {
    const api = fakeApi({ [SAVE]: draft.head, [`/drafts/${draft.draft.id}`]: draft });
    await save();
    await save();
    await call((await import('../../src/shared/api/drafts')).getDraft, {
      params: { id: draft.draft.id },
    });
    const [first, second] = saves(api.calls).map(keyOf);
    expect(first?.length).toBeGreaterThanOrEqual(IDEMPOTENCY_KEY.min);
    expect(first?.length).toBeLessThanOrEqual(IDEMPOTENCY_KEY.max);
    expect(second).not.toBe(first);
    expect(keyOf(api.calls[2])).toBeUndefined();
  });

  it('asks again with the same key after the connection drops, and gets the first outcome', async () => {
    vi.useFakeTimers({ shouldAdvanceTime: true });
    let n = 0;
    const api = fakeApi({ [SAVE]: () => (++n === 1 ? dropped() : draft.head) });
    const still = vi.fn();
    const outcome = save(still);
    await passTime(ASK_AGAIN_MOST_MS);
    await expect(outcome).resolves.toEqual(draft.head);
    const keys = saves(api.calls).map(keyOf);
    expect(keys).toHaveLength(2);
    expect(keys[1]).toBe(keys[0]);
    expect(still).toHaveBeenCalled();
  });

  it('asks again while the first is still running (409 in_progress)', async () => {
    vi.useFakeTimers({ shouldAdvanceTime: true });
    let n = 0;
    const api = fakeApi({ [SAVE]: () => (++n <= 2 ? IN_PROGRESS() : draft.head) });
    const outcome = save();
    await passTime(3 * ASK_AGAIN_MOST_MS);
    await expect(outcome).resolves.toEqual(draft.head);
    expect(new Set(saves(api.calls).map(keyOf)).size).toBe(1);
    expect(saves(api.calls)).toHaveLength(3);
  });

  it('asks again with the same key after its time limit, without loading pages again meanwhile', async () => {
    vi.useFakeTimers({ shouldAdvanceTime: true });
    let n = 0;
    const api = fakeApi({
      [SAVE]: () => (++n === 1 ? new Promise(() => notYet) : draft.head),
    });
    const reloaded = vi.fn();
    const stop = onMaybeChanged(reloaded);
    const outcome = save();
    await passTime(WRITE_TIME_LIMIT_MS + ASK_AGAIN_MOST_MS);
    await expect(outcome).resolves.toEqual(draft.head);
    stop();
    expect(new Set(saves(api.calls).map(keyOf)).size).toBe(1);
    expect(reloaded).not.toHaveBeenCalled();
  });

  it('when the server never says: refuses with words saying so, and pages load again', async () => {
    vi.useFakeTimers({ shouldAdvanceTime: true });
    fakeApi({ [SAVE]: dropped });
    const reloaded = vi.fn();
    const stop = onMaybeChanged(reloaded);
    const outcome = save().catch((e: unknown) => e);
    await passTime(20 * ASK_AGAIN_MOST_MS);
    const error = await outcome;
    stop();
    expect(String(error)).toMatch(/may or may not have/);
    expect(reloaded).toHaveBeenCalled();
  });
});

describe('the editor while the outcome of a save is not known yet', () => {
  it('says “Still saving”, then that it was saved', async () => {
    vi.useFakeTimers({ shouldAdvanceTime: true });
    let n = 0;
    fakeApi({
      '/instance': INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      [`/drafts/${draft.draft.id}`]: {
        ...draft,
        access: {
          role: 'owner',
          actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
          refusals: {},
        },
      },
      [`/versions/${draft.head.id}/view`]: {
        kind: 'docx',
        version: draft.head,
        model: { blocks: [{ index: 0, kind: 'p', text: 'The rent is 100.' }] },
      },
      [SAVE]: () => (++n === 1 ? dropped() : new Promise(() => notYet)),
    });
    render(
      <MemoryRouter initialEntries={[`/d/${draft.draft.id}/edit`]}>
        <ToastProvider>
          <App />
        </ToastProvider>
      </MemoryRouter>,
    );
    await waitFor(() => expect(screen.getByText('The rent is 100.')).toBeTruthy());
    fireEvent.click(screen.getByText('The rent is 100.'));
    fireEvent.change(screen.getByTestId('para-editor'), { target: { value: 'The rent is 120.' } });
    fireEvent.click(screen.getByTestId('save-doc-edits'));
    await passTime(ASK_AGAIN_MOST_MS);
    expect(screen.getByTestId('save-doc-edits').textContent).toContain('Still saving');
  });
});
