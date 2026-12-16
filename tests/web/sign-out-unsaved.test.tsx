// @vitest-environment jsdom
/**
 * Signing out forgets what the browser keeps for the person (so nobody else on a shared browser
 * ever sees it), and it used to do so without a word: two unsaved edits were gone after signing
 * back in. Now, when anything is kept that would be lost, signing out asks first, saying what;
 * staying keeps it. A sign-out in one tab is heard by the person's other tabs, which forget their
 * copies too and show sign-in, rather than write them back when shown again.
 */
import { act, fireEvent, render, screen, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { beforeEach, describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import {
  checkKept,
  keepFor,
  KEPT,
  keptWork,
  onKeptElsewhere,
  readKept,
  writeKept,
} from '../../src/web/kept';
import { keptWorkWords } from '../../src/web/identity/kept-work-words';
import { failing, fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crPage from './fixtures/change-requests-5.json';
import { ADA, INSTANCE } from './instances';
import { freshTab, sharedText, storedText, writtenByAnotherTab } from './storage-modes';

const EDITS = '{"cells":{"Inputs":{"2:2":"999"}}}';

beforeEach(() => {
  freshTab();
  keepFor(null);
});

function openApp(): void {
  let signedIn = true;
  fakeApi({
    '/instance': INSTANCE,
    '/me': () => (signedIn ? ADA : failing(401, 'Sign in to go on.')()),
    '/auth/sign-out': () => {
      signedIn = false;
      return { ok: true };
    },
    '/bootstrap': bootstrap,
    '/me/notifications/unread-count': { unread: 0 },
    '/change-requests/5': crPage,
  });
  render(
    <MemoryRouter initialEntries={['/cr/5']}>
      <App />
    </MemoryRouter>,
  );
}

async function pressSignOut(): Promise<void> {
  await screen.findByTestId('new-comment');
  fireEvent.click(screen.getByRole('button', { name: /Ada Lovelace/ }));
  fireEvent.click(screen.getByRole('button', { name: 'Sign out' }));
}

/** Ada's unsaved edits to a draft, kept as the editor keeps them. */
function adaHasEdits(): void {
  keepFor(ADA.id);
  writeKept(KEPT.editor(28), EDITS);
}

describe('signing out with unsaved work', () => {
  it('asks first, saying what would be lost', async () => {
    adaHasEdits();
    openApp();
    await pressSignOut();
    const dialog = await screen.findByRole('dialog');
    expect(dialog.textContent).toContain('unsaved edits to 1 draft');
    expect(dialog.textContent).toContain('nobody else who uses this browser');
  });

  it('staying signed in keeps the work', async () => {
    adaHasEdits();
    openApp();
    await pressSignOut();
    fireEvent.click(
      within(await screen.findByRole('dialog')).getByRole('button', { name: 'Cancel' }),
    );
    expect(screen.queryByRole('dialog')).toBeNull();
    expect(screen.queryByRole('heading', { name: 'Sign in' })).toBeNull();
    expect(readKept(KEPT.editor(28))).toBe(EDITS);
  });

  it('signing out anyway forgets it, and nothing of it stays in the browser', async () => {
    adaHasEdits();
    openApp();
    await pressSignOut();
    fireEvent.click(await screen.findByTestId('sign-out-anyway'));
    await screen.findByRole('heading', { name: 'Sign in' });
    expect(storedText()).not.toContain('999');
  });

  it('with nothing kept, signs out at once', async () => {
    openApp();
    await pressSignOut();
    await screen.findByRole('heading', { name: 'Sign in' });
    expect(screen.queryByRole('dialog')).toBeNull();
  });
});

/**
 * Another tab of this browser, as the app's tabs answer on their channel: it holds `places` (each
 * kept key, without the person's prefix, with its text) for Ada, in its own session storage.
 */
function anotherTabHolding(places: [string, string][]): () => void {
  const channel = new BroadcastChannel('kept-work');
  channel.addEventListener(
    'message',
    (event: MessageEvent<{ kind: string; id: string; person: string }>) => {
      if (event.data.kind !== 'ask' || event.data.person !== ADA.id) return;
      // oxlint-disable-next-line unicorn/require-post-message-target-origin -- a BroadcastChannel takes no target origin
      channel.postMessage({ kind: 'held', id: event.data.id, places });
    },
  );
  return () => channel.close();
}

describe('work kept in the person’s other tabs', () => {
  it('a comment typed in another tab is counted, and said to be there', async () => {
    const close = anotherTabHolding([[KEPT.comment(5, null), 'Typed in the other tab']]);
    openApp();
    await pressSignOut();
    const dialog = await screen.findByRole('dialog');
    close();
    expect(dialog.textContent).toContain('1 comment or note typed and not yet sent');
    expect(dialog.textContent).toContain('in another tab');
  });

  it('counted once with this tab’s own: the same edits kept past the tab are one piece of work', async () => {
    adaHasEdits();
    const close = anotherTabHolding([
      [KEPT.editor(28), EDITS],
      [KEPT.review(5), 'A note'],
    ]);
    openApp();
    await pressSignOut();
    const dialog = await screen.findByRole('dialog');
    close();
    expect(dialog.textContent).toContain('unsaved edits to 1 draft');
    expect(dialog.textContent).toContain('1 comment or note typed and not yet sent');
    expect(dialog.textContent).toContain('1 of them in another tab');
  });
});

describe('what would be lost, in words', () => {
  it('counts each kind, kept in this page or past the tab', () => {
    keepFor(ADA.id);
    writeKept(KEPT.editor(28), EDITS);
    writeKept(KEPT.editor(29), EDITS);
    writeKept(KEPT.decisions(5), '{"a":"main"}');
    writeKept(KEPT.comment(5, null), 'Half a thought');
    // bookkeeping, not work: never named
    writeKept(KEPT.pause('comment'), '123');
    expect(keptWorkWords(keptWork(ADA.id))).toBe(
      'unsaved edits to 2 drafts, merge decisions not yet merged on 1 change request and 1 comment or note typed and not yet sent',
    );
  });
});

/** Another tab of this browser changed local storage, as the browser tells this one. */
function fromAnotherTab(key: string, newValue: string | null): void {
  act(() => {
    window.dispatchEvent(new StorageEvent('storage', { key, newValue }));
  });
}

describe('a sign-out in another tab', () => {
  it('forgets this tab’s copies too, and showing the tab again writes nothing back', () => {
    adaHasEdits();
    fromAnotherTab('kept-signed-out', `${ADA.id} 1`);
    checkKept();
    expect(storedText()).not.toContain('999');
    keepFor(ADA.id);
    expect(readKept(KEPT.editor(28))).toBe('');
  });

  it('shows sign-in in this tab', async () => {
    openApp();
    await screen.findByTestId('new-comment');
    fromAnotherTab('kept-signed-out', `${ADA.id} 1`);
    await screen.findByRole('heading', { name: 'Sign in' });
  });
});

/** The other tab wrote its edits for the draft past the tab, as the browser shares them. */
function otherTabWrites(text: string): void {
  writtenByAnotherTab(`kept:${ADA.id}:${KEPT.editor(28)}`, text);
  fromAnotherTab(`kept:${ADA.id}:${KEPT.editor(28)}`, text);
}

describe('the same draft edited in two tabs', () => {
  it('the tab that writes over the other’s edits is told too, not only the other', () => {
    keepFor(ADA.id);
    expect(readKept(KEPT.editor(28))).toBe('');
    let told = 0;
    const stop = onKeptElsewhere(KEPT.editor(28), () => {
      told += 1;
    });
    // the other tab typed first; this one had nothing of its own yet, so nothing is lost here
    otherTabWrites('{"cells":{"Inputs":{"11:2":"111"}}}');
    expect(told).toBe(0);
    // this tab types now: a reload of either finds this tab's, the other's are past reach
    writeKept(KEPT.editor(28), '{"cells":{"Inputs":{"12:2":"222"}}}');
    stop();
    expect(told).toBe(1);
  });

  it('showing a tab again does not write its edits back over the other tab’s', () => {
    adaHasEdits();
    otherTabWrites('{"cells":{"Inputs":{"3:2":"5"}}}');
    checkKept();
    // what a reload finds is the last edits typed, as the banner says, not the last tab shown
    expect(sharedText(`kept:${ADA.id}:${KEPT.editor(28)}`)).toBe(
      '{"cells":{"Inputs":{"3:2":"5"}}}',
    );
  });

  it('this tab is told when the other writes different edits for it', () => {
    adaHasEdits();
    let told = 0;
    const stop = onKeptElsewhere(KEPT.editor(28), () => {
      told += 1;
    });
    fromAnotherTab(`kept:${ADA.id}:${KEPT.editor(28)}`, '{"cells":{"Inputs":{"3:2":"5"}}}');
    // the same edits written again, or another draft's, are no clash
    fromAnotherTab(`kept:${ADA.id}:${KEPT.editor(28)}`, EDITS);
    fromAnotherTab(`kept:${ADA.id}:${KEPT.editor(30)}`, '{}');
    stop();
    expect(told).toBe(1);
  });
});
