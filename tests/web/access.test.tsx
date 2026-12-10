// @vitest-environment jsdom
/**
 * What a role allows is read from the page's `access.actions`, never from the role's name, and
 * why not is said once per page in the server's own words (`access.refusals`).
 */
import { render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { WorkspaceAccess } from '../../src/shared/api/members';
import { can, missing, refusal } from '../../src/web/access';
import { App } from '../../src/web/App';
import { RoleNote } from '../../src/web/components/RoleNote';
import { failing, fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { ADA, INSTANCE } from './instances';

const COMMENT =
  'You are a viewer in this workspace; only owners, editors and reviewers can comment.';
const CHANGE =
  'You are a viewer in this workspace; only owners and editors can change files, drafts and change requests.';
const VIEWER: WorkspaceAccess = {
  role: 'viewer',
  actions: ['read'],
  refusals: { comment: COMMENT, review: COMMENT, contribute: CHANGE },
};
const REVIEWER: WorkspaceAccess = {
  role: 'reviewer',
  actions: ['read', 'comment', 'review'],
  refusals: { contribute: 'You are a reviewer in this workspace; only its owners can merge here.' },
};
/** an owner whose page leaves out an action, as the server may: the actions decide */
const OWNER_WITHOUT_MERGE: WorkspaceAccess = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'manage', 'administer'],
  refusals: {},
};

describe('what a role allows', () => {
  it('comes from the actions, not the role', () => {
    expect(can(OWNER_WITHOUT_MERGE, 'merge')).toBe(false);
    expect(can(REVIEWER, 'review')).toBe(true);
    expect(missing(REVIEWER, ['comment', 'contribute', 'merge'])).toEqual(['contribute', 'merge']);
  });

  it('says why not in the server’s words, and something even when it gave none', () => {
    expect(refusal(VIEWER, 'contribute')).toBe(CHANGE);
    expect(refusal(REVIEWER, 'review')).toBeNull();
    expect(refusal(OWNER_WITHOUT_MERGE, 'merge')).toBe('You cannot do this here.');
  });
});

describe('the role note', () => {
  it('says the server’s reasons for what the page does not offer, each once', () => {
    render(<RoleNote access={VIEWER} relevant={['comment', 'review', 'contribute']} />);
    expect(screen.getByTestId('role-note').textContent).toBe(`${COMMENT} ${CHANGE}`);
  });

  it('is not shown when everything the page offers is allowed', () => {
    render(<RoleNote access={REVIEWER} relevant={['comment', 'review']} />);
    expect(screen.queryByTestId('role-note')).toBeNull();
  });
});

describe('a workspace you are not in', () => {
  it('reads as not found or not yours, as the server cannot say which', async () => {
    fakeApi({
      '/instance': INSTANCE,
      '/me': ADA,
      '/bootstrap': bootstrap,
      '/workspaces/99': failing(404, 'Workspace not found'),
    });
    render(
      <MemoryRouter initialEntries={['/w/99']}>
        <App />
      </MemoryRouter>,
    );
    const alert = await screen.findByRole('alert');
    expect(alert.textContent).toContain('Workspace not found, or you do not have access to it.');
  });
});
