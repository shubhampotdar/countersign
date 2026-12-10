// @vitest-environment jsdom
/**
 * Asking for review offers only the workspace's members whose role lets them review: the server
 * refuses anyone else, so offering them (or suggesting one) only leads to a refusal.
 */
import { render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { Member } from '../../src/shared/api/members';
import type { DraftRecord, FileRecord } from '../../src/shared/api/records';
import { AskReviewModal } from '../../src/web/pages/draft/AskReviewModal';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';

const AT = '2026-12-01T09:00:00.000Z';
const FILE: FileRecord = {
  id: 7,
  workspaceId: 3,
  name: 'SampleDoc.docx',
  kind: 'docx',
  createdBy: 'priya',
  createdAt: AT,
  mainVersionId: 43,
};
const DRAFT: DraftRecord = {
  id: 28,
  fileId: 7,
  name: 'A change',
  createdBy: 'priya',
  createdAt: AT,
  baseVersionId: 43,
  headVersionId: 44,
  status: 'active',
};
const member = (id: string, role: Member['role']): Member => {
  const user = bootstrap.users.find((u) => u.id === id);
  if (!user) throw new Error(`no ${id} in the fixture`);
  return { user: { ...user, email: null }, role, addedAt: AT };
};

describe('asking for review', () => {
  it('offers only members who may review, and suggests none who may not', async () => {
    fakeApi({
      '/bootstrap': bootstrap,
      '/workspaces/3/members': {
        items: [
          member('priya', 'editor'),
          member('elena', 'owner'),
          member('sarah', 'reviewer'),
          member('david', 'viewer'),
        ],
        nextCursor: null,
      },
    });
    render(
      <MemoryRouter>
        <ToastProvider>
          <SessionProvider userId="priya" account={null}>
            <AskReviewModal
              draft={DRAFT}
              file={FILE}
              onClose={() => undefined}
              onStale={() => undefined}
            />
          </SessionProvider>
        </ToastProvider>
      </MemoryRouter>,
    );
    expect(await screen.findByTestId('reviewer-sarah')).toBeTruthy();
    expect(screen.getByTestId('reviewer-elena')).toBeTruthy();
    // the viewer is not offered, though the demo would suggest them for a document
    expect(screen.queryByTestId('reviewer-david')).toBeNull();
    // nor is the author
    expect(screen.queryByTestId('reviewer-priya')).toBeNull();
  });
});
