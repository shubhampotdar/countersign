// @vitest-environment jsdom
/**
 * A tab whose person has changed (someone else signed in from another tab) sends no upload, whether
 * the file was chosen with the button or dropped on the card: nothing reaches the server, and no
 * version is made in the name of the person the tab shows.
 */
import { act, fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { USER_HEADER } from '../../src/shared/api/common';
import { newTab, request, showPerson } from '../../src/web/api/client';
import { keepFor } from '../../src/web/kept';
import { UploadCard } from '../../src/web/pages/draft/UploadCard';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { PRIYA } from './instances';
import { freshTab } from './storage-modes';

let sent: string[] = [];
beforeEach(() => {
  freshTab();
  keepFor(PRIYA.id);
  sent = [];
  vi.stubGlobal(
    'fetch',
    vi.fn((input: string, init?: RequestInit) => {
      sent.push(`${init?.method ?? 'GET'} ${input}`);
      // Marcus signed in from another tab: every answer is now his
      return Promise.resolve(
        Response.json({ id: 'marcus' }, { headers: { [USER_HEADER]: 'marcus' } }),
      );
    }),
  );
});
afterEach(() => {
  vi.unstubAllGlobals();
  newTab();
});

async function leftBehind(): Promise<void> {
  showPerson(PRIYA);
  await request('/me').catch(() => undefined);
  sent = [];
}

function card(): void {
  render(
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <UploadCard
            draftId={9}
            headVersionId={44}
            kind="xlsx"
            fileName="Model.xlsx"
            onDone={() => undefined}
          />
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>,
  );
}

const MODEL = new File(['x'], 'Model.xlsx');

it.each([
  [
    'chosen with the button',
    () => fireEvent.change(screen.getByTestId('upload-input'), { target: { files: [MODEL] } }),
  ],
  [
    'dropped on the card',
    () =>
      fireEvent.drop(screen.getByRole('button', { name: /Drop your edited workbook/ }), {
        dataTransfer: { files: [MODEL] },
      }),
  ],
])('a file %s is not sent', async (_how, choose) => {
  await leftBehind();
  card();
  choose();
  expect(screen.getByText('Model.xlsx')).toBeTruthy();
  await act(async () => {
    fireEvent.click(screen.getByTestId('upload-submit'));
    await Promise.resolve();
  });
  expect(sent.filter((call) => call.startsWith('POST'))).toEqual([]);
});
