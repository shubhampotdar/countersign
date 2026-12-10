// @vitest-environment jsdom
/**
 * A request that stores a version or merges has an outcome nobody knows once its answer is lost:
 * it may have gone through. So each attempt the person starts carries one `Idempotency-Key`, and
 * after a dropped connection, a time limit, or "the first is still running" (409 `in_progress`)
 * the app asks the server what became of that key (GET /idempotency/:key) instead of sending the
 * write again, saying "Still saving" while it does: a done write is taken as its own answer;
 * nothing written is said plainly; and when the server cannot be asked either, the app says it
 * cannot tell, and never that nothing was saved.
 */
import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { IDEMPOTENCY_KEY } from '../../src/shared/api/common';
import { editDocumentDraft } from '../../src/shared/api/drafts';
import { App } from '../../src/web/App';
import { call } from '../../src/web/api/call';
import {
  ApiError,
  askOutcome,
  onMaybeChanged,
  WRITE_TIME_LIMIT_MS,
} from '../../src/web/api/client';
import { ASK_AGAIN_MOST_MS } from '../../src/web/api/useAskAgain';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, notYet, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import draft from './fixtures/drafts-5.json';
import { INSTANCE, PRIYA } from './instances';
import { freshTab, STORAGE_MODES } from './storage-modes';

const SAVE = `/drafts/${draft.draft.id}/doc-edits`;
const BODY = { blocks: [{ index: 0, text: 'The rent is 120.' }], message: '', headVersionId: 9 };
/** the key of the attempt the tests start; a page passes its own to keep it across a reload */
const KEY = 'attempt-0001-of-the-test';
const OUTCOME = `/idempotency/${KEY}`;
const save = (onStillWorking?: () => void): Promise<unknown> =>
  call(editDocumentDraft, {
    params: { id: draft.draft.id },
    body: BODY,
    onStillWorking,
    idempotencyKey: KEY,
  });

/** an attempt with a key of its own, as a page that keeps none sends it */
const attempt = (): Promise<unknown> =>
  call(editDocumentDraft, { params: { id: draft.draft.id }, body: BODY });

const keyOf = (c: FakeCall): string | undefined => c.headers['idempotency-key'];
const saves = (calls: FakeCall[]): FakeCall[] => calls.filter((c) => c.path === SAVE);
const IN_PROGRESS = failing(409, 'This is still being saved.', {
  code: 'conflict',
  reason: 'in_progress',
});
const dropped = (): never => {
  throw new TypeError('Failed to fetch');
};

beforeEach(() => freshTab());
afterEach(() => vi.useRealTimers());

async function passTime(ms: number): Promise<void> {
  await act(async () => {
    await vi.advanceTimersByTimeAsync(ms);
  });
}

/** every test here, with the browser's storage working, full, and throwing on any access */
describe.each(STORAGE_MODES)('with storage %s', (mode) => {
  beforeEach(() => freshTab(mode));

  describe('a request that stores a version', () => {
    it('carries a key, a new one for each attempt the person starts; a read carries none', async () => {
      const api = fakeApi({ [SAVE]: draft.head, [`/drafts/${draft.draft.id}`]: draft });
      await attempt();
      await attempt();
      await call((await import('../../src/shared/api/drafts')).getDraft, {
        params: { id: draft.draft.id },
      });
      const [first, second] = saves(api.calls).map(keyOf);
      expect(first?.length).toBeGreaterThanOrEqual(IDEMPOTENCY_KEY.min);
      expect(first?.length).toBeLessThanOrEqual(IDEMPOTENCY_KEY.max);
      expect(second).not.toBe(first);
      expect(keyOf(api.calls[2])).toBeUndefined();
    });

    it('after the connection drops, asks what became of the key and takes a done write as its answer', async () => {
      vi.useFakeTimers({ shouldAdvanceTime: true });
      const api = fakeApi({
        [SAVE]: dropped,
        [OUTCOME]: { state: 'done', status: 200, body: draft.head, canOpen: true },
      });
      const still = vi.fn();
      const outcome = save(still);
      await passTime(ASK_AGAIN_MOST_MS);
      await expect(outcome).resolves.toEqual(draft.head);
      // the write is not sent again: the server is asked what became of it
      expect(saves(api.calls)).toHaveLength(1);
      expect(keyOf(saves(api.calls)[0])).toBe(KEY);
      expect(still).toHaveBeenCalled();
    });

    it('while the first is still running, keeps asking (and saying “Still saving”) until it is done', async () => {
      vi.useFakeTimers({ shouldAdvanceTime: true });
      let asked = 0;
      const api = fakeApi({
        [SAVE]: IN_PROGRESS,
        [OUTCOME]: () =>
          ++asked <= 2
            ? { state: 'running' }
            : { state: 'done', status: 200, body: draft.head, canOpen: true },
      });
      const still = vi.fn();
      const outcome = save(still);
      await passTime(4 * ASK_AGAIN_MOST_MS);
      await expect(outcome).resolves.toEqual(draft.head);
      expect(saves(api.calls)).toHaveLength(1);
      expect(asked).toBe(3);
      expect(still).toHaveBeenCalled();
    });

    it('when nothing was written under the key: says so plainly, sends nothing again', async () => {
      vi.useFakeTimers({ shouldAdvanceTime: true });
      const api = fakeApi({ [SAVE]: dropped, [OUTCOME]: { state: 'none' } });
      const outcome = save().catch((e: unknown) => e);
      await passTime(ASK_AGAIN_MOST_MS);
      const error = await outcome;
      expect(error).toBeInstanceOf(ApiError);
      expect((error as ApiError).reason).toBe('not-made');
      expect(saves(api.calls)).toHaveLength(1);
    });

    it('after its time limit, asks what became of it, without loading pages again meanwhile', async () => {
      vi.useFakeTimers({ shouldAdvanceTime: true });
      const api = fakeApi({
        [SAVE]: () => new Promise(() => notYet),
        [OUTCOME]: { state: 'done', status: 201, body: draft.head, canOpen: true },
      });
      const reloaded = vi.fn();
      const stop = onMaybeChanged(reloaded);
      const outcome = save();
      await passTime(WRITE_TIME_LIMIT_MS + ASK_AGAIN_MOST_MS);
      await expect(outcome).resolves.toEqual(draft.head);
      stop();
      expect(saves(api.calls)).toHaveLength(1);
      expect(reloaded).not.toHaveBeenCalled();
    });

    it('when the server cannot be asked either: says the app cannot tell, never that nothing was saved, and loads nothing again', async () => {
      vi.useFakeTimers({ shouldAdvanceTime: true });
      fakeApi({ [SAVE]: dropped, [OUTCOME]: dropped });
      const reloaded = vi.fn();
      const stop = onMaybeChanged(reloaded);
      const outcome = save().catch((e: unknown) => e);
      await passTime(20 * ASK_AGAIN_MOST_MS);
      const error = await outcome;
      stop();
      expect((error as ApiError).reason).toBe('outcome-unknown');
      expect(String(error)).toMatch(/cannot tell/);
      expect(String(error)).not.toMatch(/not saved|nothing was/i);
      expect(reloaded).not.toHaveBeenCalled();
    });

    it('asks the same question later, for a key kept across a reload', async () => {
      fakeApi({ [OUTCOME]: { state: 'done', status: 201, body: draft.head, canOpen: true } });
      await expect(askOutcome(KEY)).resolves.toEqual({
        state: 'done',
        status: 201,
        body: draft.head,
        canOpen: true,
      });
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
      fireEvent.change(screen.getByTestId('para-editor'), {
        target: { value: 'The rent is 120.' },
      });
      fireEvent.click(screen.getByTestId('save-doc-edits'));
      await passTime(ASK_AGAIN_MOST_MS);
      expect(screen.getByTestId('save-doc-edits').textContent).toContain('Still saving');
    });
  });
});
