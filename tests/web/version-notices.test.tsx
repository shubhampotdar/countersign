// @vitest-environment jsdom
/**
 * What the newest version's file says of itself (a workbook that asks Excel to recalculate when
 * opened, so its stored values may be out of date) is said where the draft is read and reviewed,
 * not only on the version's own page: a reviewer reads the values in the comparison.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, notYet } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import draftFixture from './fixtures/drafts-5.json';
import { settle, until } from './page-clock';
import { INSTANCE, PRIYA } from './instances';

const RECALC =
  'This file asks Excel to recalculate it when it is opened, so the values it stores may be out of date until it is opened and saved in Excel.';

function open(at: string): void {
  fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/change-requests/5': { ...crFixture, head: { ...crFixture.head, notices: [RECALC] } },
    '/change-requests/5/diff': () => new Promise(() => notYet),
    [`/drafts/${draftFixture.draft.id}`]: {
      ...draftFixture,
      head: { ...draftFixture.head, notices: [RECALC] },
    },
  });
  render(
    <MemoryRouter initialEntries={[at]}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
}

describe('the newest version’s notices', () => {
  it('are said above the change request’s comparison', async () => {
    open('/cr/5/changes');
    expect((await screen.findByTestId('notices')).textContent).toContain(RECALC);
  });

  it('are said on the draft page', async () => {
    open(`/d/${draftFixture.draft.id}`);
    expect((await screen.findByTestId('notices')).textContent).toContain(RECALC);
  });

  it('are said once on the draft page after an upload brings them', async () => {
    const OWNER = {
      role: 'owner',
      actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
      refusals: {},
    };
    const NEWER = {
      ...draftFixture.head,
      id: draftFixture.head.id + 1,
      number: 2,
      notices: [RECALC],
    };
    const draftPath = `/drafts/${draftFixture.draft.id}`;
    let uploaded = false;
    const { calls } = fakeApi({
      '/instance': INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      [`/drafts/${draftFixture.draft.id}`]: () => ({
        ...draftFixture,
        access: OWNER,
        head: uploaded ? NEWER : draftFixture.head,
      }),
      [`/drafts/${draftFixture.draft.id}/versions`]: () => {
        uploaded = true;
        return NEWER;
      },
    });
    render(
      <MemoryRouter initialEntries={[`/d/${draftFixture.draft.id}`]}>
        <ToastProvider>
          <App />
        </ToastProvider>
      </MemoryRouter>,
    );
    fireEvent.change(await screen.findByTestId('upload-input'), {
      target: { files: [new File(['x'], 'Lease.docx')] },
    });
    fireEvent.click(screen.getByTestId('upload-submit'));
    await screen.findByTestId('notices');
    await waitFor(() => expect(screen.getAllByText(RECALC)).toHaveLength(1));
    // and it stays so once the page has the new version
    await until(() => uploaded && calls.filter((c) => c.path === draftPath).length > 1);
    await settle();
    expect(screen.getAllByText(RECALC)).toHaveLength(1);
  });
});
