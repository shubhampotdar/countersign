// @vitest-environment jsdom
/**
 * A closed change request cannot be reopened while another is open on its draft. The page says
 * why, in the server's words (`access.refusals.reopen`), with a link to that other request, and
 * offers no Reopen button that would only be refused again.
 */
import { render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { ChangeRequestPageData } from '../../src/shared/api/change-requests';
import { MergeBox } from '../../src/web/pages/change-request/merge-box/MergeBox';
import { ToastProvider } from '../../src/web/toast';
import crFixture from './fixtures/change-requests-5.json';

const WHY = 'Another change request is open on this draft: close it before reopening this one.';
const OWNER = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};

function closed(refusals: Record<string, string>, openRequestId: number | null): void {
  const data = {
    ...crFixture,
    cr: { ...crFixture.cr, status: 'closed' },
    access: { ...OWNER, refusals },
    openRequestId,
  } as unknown as ChangeRequestPageData;
  render(
    <MemoryRouter>
      <ToastProvider>
        <MergeBox data={data} reload={() => undefined} />
      </ToastProvider>
    </MemoryRouter>,
  );
}

describe('a closed change request', () => {
  it('is offered to reopen when nothing stands in the way', () => {
    closed({}, null);
    expect(screen.getByRole('button', { name: /Reopen/ })).toBeTruthy();
  });

  it('says why it cannot be reopened, links to the request open on its draft, and offers no Reopen', () => {
    closed({ reopen: WHY }, 9);
    expect(screen.queryByRole('button', { name: /Reopen/ })).toBeNull();
    expect(screen.getByTestId('reopen-refused').textContent).toContain(WHY);
    expect(screen.getByRole('link', { name: /the open change request/ }).getAttribute('href')).toBe(
      '/cr/9',
    );
  });
});
