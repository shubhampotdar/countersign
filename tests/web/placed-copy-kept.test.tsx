// @vitest-environment jsdom
/**
 * A returned copy that has been read is held by the server for an hour, and what the person typed
 * about it is theirs: neither is lost to a reload. The page opens again on the held copy, with its
 * name and the note, ready to place. Once the hour has passed (or the server no longer has it),
 * the page says so in words that are true, keeps the note, and asks for the file again. It is kept
 * for the person who read it only, and cancelling throws it away.
 */
import { act, fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { COPY_TOKEN_MINUTES } from '../../src/shared/api/files';
import { App } from '../../src/web/App';
import { keepFor } from '../../src/web/kept';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, failing, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import filePage from './fixtures/files-1.json';
import { ADA, INSTANCE, PRIYA } from './instances';
import { PLACED } from './placed';
import { freshTab } from './storage-modes';

const FILE = filePage.file.id;
const NOTE = 'Lender’s comments, received 9 Dec';
const COPY = 'Model - lender.xlsx';
const MINUTE_MS = 60_000;

beforeEach(() => {
  freshTab();
  keepFor(PRIYA.id);
});
afterEach(() => {
  vi.useRealTimers();
});

const realSetTimeout = globalThis.setTimeout;
async function until(seen: () => boolean): Promise<void> {
  for (let step = 0; step < 300 && !seen(); step += 1) {
    await act(async () => {
      await new Promise((resolve) => {
        realSetTimeout(resolve, 10);
      });
    });
  }
}

function openFile(answers: Record<string, unknown> = {}): {
  calls: FakeCall[];
  unmount: () => void;
} {
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    [`/files/${FILE}`]: filePage,
    [`/files/${FILE}/place`]: { ...PLACED, originalName: COPY },
    [`/files/${FILE}/place/draft`]: { draft: { id: 77, name: 'Returned copy' } },
    ...answers,
  });
  const { unmount } = render(
    <MemoryRouter initialEntries={[`/f/${FILE}`]}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  return { calls: api.calls, unmount };
}

/** Reads a copy in the dialog and types a note for it. */
async function readCopyAndType(): Promise<void> {
  fireEvent.click(await screen.findByTestId('place-copy'));
  fireEvent.change(await screen.findByTestId('place-input'), {
    target: { files: [new File(['x'], COPY)] },
  });
  fireEvent.change(await screen.findByTestId('place-message'), { target: { value: NOTE } });
}

describe('a returned copy read, then the page loaded again', () => {
  it('while the server holds it: the dialog is back on it, with its name and the note, ready to place', async () => {
    const first = openFile();
    await readCopyAndType();
    first.unmount();
    const { calls } = openFile();
    await until(() => screen.queryByTestId('place-result') !== null);
    expect(screen.getByTestId('place-result').textContent).toContain(COPY);
    expect((screen.getByTestId('place-message') as HTMLInputElement).value).toBe(NOTE);
    // it is not read again: the server's hold is used as it is
    expect(calls.filter((c) => c.path.endsWith('/place'))).toHaveLength(0);
    fireEvent.click(screen.getByTestId('place-open'));
    await until(() => calls.some((c) => c.path.endsWith('/place/draft')));
    const sent = calls.find((c) => c.path.endsWith('/place/draft'))?.body as Record<
      string,
      unknown
    >;
    expect(sent).toMatchObject({ token: PLACED.token, message: NOTE, originalName: COPY });
  });

  it('after the hour the server holds it: says so, keeps the note, and asks for the file again', async () => {
    const first = openFile();
    await readCopyAndType();
    first.unmount();
    vi.useFakeTimers({
      shouldAdvanceTime: true,
      now: Date.now() + (COPY_TOKEN_MINUTES + 1) * MINUTE_MS,
    });
    openFile();
    await until(() => screen.queryByTestId('place-lapsed') !== null);
    const said = screen.getByTestId('place-lapsed').textContent ?? '';
    expect(said).toContain(COPY);
    expect(said).toMatch(/no longer holds|hour/);
    expect(said).toContain(NOTE);
    expect(screen.queryByTestId('place-result')).toBeNull();
    // chosen again, the note is already there
    fireEvent.change(screen.getByTestId('place-input'), {
      target: { files: [new File(['x'], COPY)] },
    });
    await until(() => screen.queryByTestId('place-message') !== null);
    expect((screen.getByTestId('place-message') as HTMLInputElement).value).toBe(NOTE);
  });

  it('when the server refuses the hold (used or expired), the note stays, also after a reload', async () => {
    const first = openFile({
      [`/files/${FILE}/place/draft`]: failing(
        409,
        'This copy is no longer held: upload it again.',
        {
          code: 'conflict',
          reason: 'copy_expired',
        },
      ),
    });
    await readCopyAndType();
    fireEvent.click(screen.getByTestId('place-open'));
    await until(() => screen.queryByTestId('place-lapsed') !== null);
    expect(screen.getByTestId('place-lapsed').textContent).toContain(NOTE);
    first.unmount();
    openFile();
    await until(() => screen.queryByTestId('place-lapsed') !== null);
    expect(screen.getByTestId('place-lapsed').textContent).toContain(NOTE);
    expect(screen.getByTestId('place-lapsed').textContent).toContain('no longer holds');
  });

  it.each(['full', 'throwing'] as const)(
    'with storage %s, the note is said to be on this page only, as a reload would show',
    async (mode) => {
      freshTab(mode);
      const first = openFile({
        [`/files/${FILE}/place/draft`]: failing(409, 'This copy is no longer held.', {
          code: 'conflict',
          reason: 'copy_expired',
        }),
      });
      await readCopyAndType();
      fireEvent.click(screen.getByTestId('place-open'));
      await until(() => screen.queryByTestId('place-lapsed') !== null);
      const said = screen.getByTestId('place-lapsed').textContent ?? '';
      expect(said).toContain(NOTE);
      expect(said).not.toContain('Your note is kept');
      expect(said).toContain('reloading the page would lose it');
      first.unmount();
    },
  );

  it('is nobody else’s: another person on the same browser sees no copy and no note', async () => {
    const first = openFile();
    await readCopyAndType();
    first.unmount();
    // Ada signs in on the same browser
    openFile({ '/me': ADA });
    await screen.findByTestId('place-copy');
    expect(screen.queryByRole('dialog')).toBeNull();
    expect(document.body.textContent).not.toContain(NOTE);
  });

  it('is thrown away by Cancel', async () => {
    const first = openFile();
    await readCopyAndType();
    fireEvent.click(screen.getByRole('button', { name: 'Cancel' }));
    first.unmount();
    openFile();
    await screen.findByTestId('place-copy');
    expect(screen.queryByRole('dialog')).toBeNull();
  });
});
