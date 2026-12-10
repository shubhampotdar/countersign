// @vitest-environment jsdom
/**
 * Who may do what, and why not, is the server's one decision (`decide` in policy.ts): the page's
 * `access` carries its actions and its refusals, and the web shows those words, never its own
 * reading of the role. For every role, on your own and on someone else's draft and change request,
 * what the page says about changing it is the server's refusal for the same act, word for word,
 * and the editor is not opened for someone whose save the server would refuse.
 *
 * The web may not import the server, so access-walk.json holds `access` as the server builds it
 * from that decision for each case (tests/server/access-refusals.test.ts checks the server side:
 * a 403 gives the same words).
 */
import { render, screen } from '@testing-library/react';
import { MemoryRouter, Route, Routes } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { WorkspaceAccess } from '../../src/shared/api/members';
import { refusal } from '../../src/web/access';
import { RoleNote } from '../../src/web/components/RoleNote';
import { CrumbsProvider } from '../../src/web/crumbs';
import { EditorPage } from '../../src/web/pages/editor/EditorPage';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import walk from './fixtures/access-walk.json';
import bootstrap from './fixtures/bootstrap.json';
import { DRAFT_PAGE } from './fixtures/typed';

const CASES = walk.map((c) => ({ ...c, access: WorkspaceAccess.parse(c.access) }));

describe('what the page says about changing a draft or request', () => {
  it.each(CASES)('$role on $whose $thing', ({ access }) => {
    for (const action of ['contribute', 'review', 'merge'] as const) {
      expect(refusal(access, action)).toBe(access.refusals[action] ?? null);
    }
    render(<RoleNote access={access} relevant={['contribute']} />);
    const reason = access.refusals.contribute;
    const note = screen.queryByTestId('role-note');
    if (reason) expect(note?.textContent).toBe(reason);
    else expect(note).toBeNull();
  });
});

describe('the editor', () => {
  it.each(CASES.filter((c) => c.thing === 'draft'))(
    'for $role on $whose draft opens only when saving is allowed',
    async ({ access }) => {
      fakeApi({
        '/bootstrap': bootstrap,
        [`/drafts/${DRAFT_PAGE.draft.id}`]: { ...DRAFT_PAGE, access },
        [`/versions/${DRAFT_PAGE.head.id}/view`]: {
          kind: 'docx',
          version: DRAFT_PAGE.head,
          model: { blocks: [] },
        },
      });
      render(
        <MemoryRouter initialEntries={[`/d/${DRAFT_PAGE.draft.id}/edit`]}>
          <CrumbsProvider>
            <ToastProvider>
              <SessionProvider userId="priya" account={null}>
                <KnownPeople users={bootstrap.users}>
                  <Routes>
                    <Route path="/d/:id/edit" element={<EditorPage />} />
                  </Routes>
                </KnownPeople>
              </SessionProvider>
            </ToastProvider>
          </CrumbsProvider>
        </MemoryRouter>,
      );
      const reason = access.refusals.contribute;
      if (reason) {
        const shut = await screen.findByTestId('editor-refused');
        expect(shut.textContent).toContain(reason);
        expect(screen.getByRole('link', { name: /Back to the draft/ }).getAttribute('href')).toBe(
          `/d/${DRAFT_PAGE.draft.id}`,
        );
        expect(screen.queryByRole('button', { name: /Save/ })).toBeNull();
      } else {
        expect(await screen.findByRole('button', { name: /Save/ })).toBeTruthy();
        expect(screen.queryByTestId('editor-refused')).toBeNull();
      }
    },
  );
});
