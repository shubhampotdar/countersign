// @vitest-environment jsdom
/**
 * A file's default reviewers: asked to review every change request opened on it. Everyone sees
 * who they are, by name; those who manage the file add people found by name and remove them.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { DefaultReviewers } from '../../src/web/pages/file/DefaultReviewers';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import filePage from './fixtures/files-1.json';

const PAVEL = {
  id: 'pavel',
  name: 'Pavel Novak',
  title: 'Counsel',
  team: 'Legal',
  initials: 'PN',
  color: '#5b4bb7',
};

function show(reviewers: string[], manages: boolean): FakeCall[] {
  const api = fakeApi({
    '/bootstrap': bootstrap,
    '/people?q=pav&workspace=1&can=review': { items: [PAVEL], nextCursor: null },
    '/files/1/default-reviewers': (call: FakeCall) => call.body,
  });
  render(
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <KnownPeople users={filePage.users}>
            <DefaultReviewers
              fileId={1}
              workspaceId={1}
              reviewers={reviewers}
              manages={manages}
              onChanged={() => undefined}
            />
          </KnownPeople>
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>,
  );
  return api.calls;
}

describe("a file's default reviewers", () => {
  it('are named, with nothing to change for someone who does not manage the file', () => {
    show(['elena'], false);
    const card = screen.getByTestId('default-reviewers');
    expect(card.textContent).toContain(filePage.users.elena.name);
    expect(screen.queryByRole('button', { name: /Remove/ })).toBeNull();
    expect(screen.queryByLabelText('Add a reviewer')).toBeNull();
  });

  it('take someone found by name, and lose someone removed', async () => {
    const calls = show(['elena'], true);
    fireEvent.change(screen.getByLabelText('Add a reviewer'), { target: { value: 'pav' } });
    fireEvent.mouseDown(await screen.findByRole('option', { name: /Pavel Novak/ }));
    await waitFor(() =>
      expect(calls.find((c) => c.method === 'PUT')?.body).toEqual({
        reviewers: ['elena', 'pavel'],
        shownReviewers: ['elena'],
      }),
    );
    // the list is held while the first save is out: Remove is pressed once it can be
    const remove = screen.getByRole('button', { name: `Remove ${filePage.users.elena.name}` });
    await waitFor(() => expect((remove as HTMLButtonElement).disabled).toBe(false));
    fireEvent.click(remove);
    await waitFor(() =>
      expect(calls.filter((c) => c.method === 'PUT')[1]?.body).toEqual({
        reviewers: ['pavel'],
        shownReviewers: ['elena', 'pavel'],
      }),
    );
    // the button pressed is gone with its chip: focus goes to the card's heading (review of B4)
    await waitFor(() => expect(document.activeElement?.textContent).toBe('Default reviewers'));
  });
});
