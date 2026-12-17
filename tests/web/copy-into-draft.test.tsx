// @vitest-environment jsdom
/**
 * A returned copy that came from a draft still open goes back into it, but only its author and the
 * workspace's owners may add to someone else's draft. Anyone else is offered their own draft from
 * that draft's starting point; and if the server refuses all the same (403), its words are shown
 * with that offer.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { PlacedCopy } from '../../src/shared/api/files';
import { PlaceCopyModal } from '../../src/web/components/PlaceCopy';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeCall } from './fake-api';
import draft5 from './fixtures/drafts-5.json';
import { PLACED } from './placed';

/** A copy of version 9, in Elena's draft "Ten-year term", which is still open. */
const FROM_DRAFT: PlacedCopy = {
  ...PLACED,
  version: { ...PLACED.version, id: 9, draftId: 5, label: 'draft version 2' },
  draft: { id: 5, name: draft5.draft.name, status: 'active', baseVersionId: 6 },
  suggestion: 'add-to-draft',
};
const REFUSED =
  'You are an editor in this workspace; only its owners can change someone else’s draft or change request.';
const OPENED = { draft: { ...draft5.draft, id: 8, createdBy: 'priya' }, version: draft5.head };

function open(as: { userId: string; owner: boolean }, refuse = false): FakeCall[] {
  const api = fakeApi({
    '/files/2/place': FROM_DRAFT,
    '/drafts/5': draft5,
    '/files/2/place/draft': (call: FakeCall) =>
      refuse && (call.body as { versionId: number }).versionId === 9
        ? failing(403, REFUSED, { code: 'forbidden' })()
        : OPENED,
  });
  render(
    <MemoryRouter>
      <ToastProvider>
        <PlaceCopyModal
          fileId={2}
          kind="xlsx"
          userId={as.userId}
          mayChangeOthersDrafts={as.owner}
          onClose={() => undefined}
        />
      </ToastProvider>
    </MemoryRouter>,
  );
  const input = document.querySelector('input[type="file"]');
  if (!input) throw new Error('no file input');
  fireEvent.change(input, { target: { files: [new File(['x'], 'Model.xlsx')] } });
  return api.calls;
}

/**
 * The button to add to the draft, once whose it is is known. Until the draft's answer comes the
 * button is busy, not disabled (it stays focusable and ignores presses), so a press then would be
 * lost: under a heavy load that answer comes late, and the press must wait for it.
 */
async function addButton(): Promise<HTMLElement> {
  const button = await screen.findByRole('button', { name: /Add as a new version of/ });
  await waitFor(() => expect(button.getAttribute('aria-busy')).toBeNull());
  return button;
}

const sent = (calls: FakeCall[]) =>
  calls.find((c) => c.path === '/files/2/place/draft' && c.method === 'POST')?.body;

describe('a returned copy from someone else’s open draft', () => {
  it('goes back into it for its author', async () => {
    const calls = open({ userId: 'elena', owner: false });
    fireEvent.click(await addButton());
    await waitFor(() => expect(sent(calls)).toMatchObject({ versionId: 9 }));
  });

  it('goes back into it for an owner', async () => {
    open({ userId: 'priya', owner: true });
    expect(await screen.findByRole('button', { name: /Add as a new version of/ })).toBeTruthy();
  });

  it('is not offered to anyone else, who starts their own draft from its starting point', async () => {
    const calls = open({ userId: 'priya', owner: false });
    const start = await screen.findByRole('button', {
      name: 'Start your own draft with this file',
    });
    expect(screen.queryByRole('button', { name: /Add as a new version of/ })).toBeNull();
    expect(screen.getByTestId('place-result').textContent).toContain(draft5.draft.name);
    fireEvent.click(start);
    await waitFor(() => expect(sent(calls)).toMatchObject({ versionId: 6 }));
  });

  it('shows the server’s words when it refuses, and offers their own draft', async () => {
    const calls = open({ userId: 'elena', owner: false }, true);
    fireEvent.click(await addButton());
    expect(await screen.findByText(REFUSED)).toBeTruthy();
    fireEvent.click(screen.getByRole('button', { name: 'Start your own draft with this file' }));
    await waitFor(() =>
      expect(calls.filter((c) => c.path === '/files/2/place/draft').at(-1)?.body).toMatchObject({
        versionId: 6,
      }),
    );
  });
});
