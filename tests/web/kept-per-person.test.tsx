// @vitest-environment jsdom
/**
 * What the browser keeps belongs to a person. For every kind of thing kept (the one registry,
 * `KEPT`): another person on the same browser sees nothing of it; the same person, after their
 * session ended and they signed in again, finds it; after they sign out, it is gone. And through
 * the app: Marcus's half-written comment is not in Priya's box after he signs out and she signs in.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { beforeEach, describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { forgetKept, keepFor, KEPT, readKept, writeKept, type KeptKind } from '../../src/web/kept';
import { fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crPage from './fixtures/change-requests-5.json';
import { ADA, INSTANCE, PRIYA } from './instances';
import { closeTab, freshTab, storedText, STORAGE_MODES } from './storage-modes';

beforeEach(() => {
  freshTab();
  keepFor(null);
});

/** A key of each kind; a kind added to `KEPT` without one here fails the typecheck. */
const SAMPLE: Record<KeptKind, string> = {
  comment: KEPT.comment(5, { sheet: 'Rent', r: 1, c: 2, addr: 'B1' }),
  reply: KEPT.reply(3),
  review: KEPT.review(5),
  askReviewTitle: KEPT.askReviewTitle(28),
  askReviewDescription: KEPT.askReviewDescription(28),
  editor: KEPT.editor(28),
  attempt: KEPT.attempt(28),
  keyed: KEPT.keyed('merge', 28),
  pause: KEPT.pause('comment'),
  placedCopy: KEPT.placedCopy(7),
  decisions: KEPT.decisions(5),
};

/** What is costly to lose outlasts the tab; the rest goes with it, as it always has. */
const OUTLASTS_THE_TAB = new Set<KeptKind>(['editor', 'attempt', 'decisions']);

describe('closing the tab and opening the app again', () => {
  it.each(Object.entries(SAMPLE))('%s: kept past it only if costly to lose', (kind, key) => {
    keepFor('marcus');
    writeKept(key, 'Marcus’s');
    closeTab();
    keepFor('marcus');
    const lasts = OUTLASTS_THE_TAB.has(kind as KeptKind) || key === KEPT.keyed('merge', 28);
    expect(readKept(key)).toBe(lasts ? 'Marcus’s' : '');
  });

  it('what outlasts the tab is still only its person’s, and goes when they sign out', () => {
    keepFor('marcus');
    writeKept(KEPT.editor(28), 'Marcus’s edits');
    closeTab();
    keepFor('priya');
    expect(readKept(KEPT.editor(28))).toBe('');
    forgetKept('marcus');
    closeTab();
    keepFor('marcus');
    expect(readKept(KEPT.editor(28))).toBe('');
    expect(storedText()).not.toContain('Marcus’s edits');
  });
});

/** The demo menu acts as `id`; the comment box, as drawn for them. */
async function actAs(id: string): Promise<HTMLTextAreaElement> {
  fireEvent.click(await screen.findByTestId('user-switcher'));
  fireEvent.click(screen.getByTestId(`as-${id}`));
  await waitFor(() =>
    expect(screen.getByTestId('user-switcher').textContent).toContain(
      id === 'priya' ? 'Priya' : 'Sarah',
    ),
  );
  return (await screen.findByTestId('new-comment')) as HTMLTextAreaElement;
}

/** every test here, with the browser's storage working, full, and throwing on any access */
describe.each(STORAGE_MODES)('with storage %s', (mode) => {
  beforeEach(() => freshTab(mode));
  describe.each(Object.entries(SAMPLE))('what is kept as %s', (_kind, key) => {
    it('is seen by nobody else on the browser', () => {
      keepFor('marcus');
      writeKept(key, 'Marcus’s');
      keepFor('priya');
      expect(readKept(key)).toBe('');
      keepFor(null);
      expect(readKept(key)).toBe('');
    });

    it('is there for the same person after their session ended', () => {
      keepFor('marcus');
      writeKept(key, 'Marcus’s');
      keepFor(null);
      keepFor('marcus');
      expect(readKept(key)).toBe('Marcus’s');
    });

    it('is gone once they sign out, and only theirs goes', () => {
      keepFor('priya');
      writeKept(key, 'Priya’s');
      keepFor('marcus');
      writeKept(key, 'Marcus’s');
      forgetKept('marcus');
      expect(readKept(key)).toBe('');
      keepFor('priya');
      expect(readKept(key)).toBe('Priya’s');
    });
  });

  describe('a comment half written when its author signs out', () => {
    it('is not in the box of the next person to sign in on that tab', async () => {
      let me = ADA;
      fakeApi({
        '/instance': INSTANCE,
        '/me': () => me,
        '/auth/sign-out': () => {
          me = PRIYA;
          return { ok: true };
        },
        '/bootstrap': bootstrap,
        '/me/notifications/unread-count': { unread: 0 },
        '/change-requests/5': crPage,
      });
      const { unmount } = render(
        <MemoryRouter initialEntries={['/cr/5']}>
          <App />
        </MemoryRouter>,
      );
      const box = (await screen.findByTestId('new-comment')) as HTMLTextAreaElement;
      fireEvent.change(box, { target: { value: 'Half a thought from Ada' } });
      fireEvent.click(screen.getByRole('button', { name: /Ada Lovelace/ }));
      fireEvent.click(screen.getByRole('button', { name: 'Sign out' }));
      // asked first, since the comment would be lost (sign-out-unsaved.test.tsx); Ada signs out anyway
      fireEvent.click(await screen.findByTestId('sign-out-anyway'));
      await screen.findByRole('heading', { name: 'Sign in' });
      unmount();
      // Priya, signed in on the same tab
      render(
        <MemoryRouter initialEntries={['/cr/5']}>
          <App />
        </MemoryRouter>,
      );
      const hers = (await screen.findByTestId('new-comment')) as HTMLTextAreaElement;
      expect(hers.value).toBe('');
      expect(storedText()).not.toContain('Half a thought');
    });
  });

  describe('a comment half written in the demo, then the menu acts as someone else', () => {
    it('is not in the other sample person’s box, and is back for its author', async () => {
      fakeApi({
        '/instance': { ...INSTANCE, demo: true },
        '/me': PRIYA,
        '/demo/sign-in': (call: FakeCall) => ({
          ...PRIYA,
          id: (call.body as { userId: string }).userId,
        }),
        '/bootstrap': bootstrap,
        '/me/notifications/unread-count': { unread: 0 },
        '/change-requests/5': crPage,
      });
      render(
        <MemoryRouter initialEntries={['/cr/5']}>
          <App />
        </MemoryRouter>,
      );
      const box = (await screen.findByTestId('new-comment')) as HTMLTextAreaElement;
      fireEvent.change(box, { target: { value: 'Half a thought from Priya' } });
      expect((await actAs('sarah')).value).toBe('');
      expect((await actAs('priya')).value).toBe('Half a thought from Priya');
    });
  });
});
