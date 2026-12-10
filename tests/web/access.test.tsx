// @vitest-environment jsdom
/**
 * What a role allows is read from the page's `access.actions`, never from the role's name, and
 * what it does not allow is said once per page in plain words.
 */
import { render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { WorkspaceAccess } from '../../src/shared/api/members';
import { can, mergeRefusal, missing } from '../../src/web/access';
import { App } from '../../src/web/App';
import { RoleNote } from '../../src/web/components/RoleNote';
import { failing, fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { ADA, INSTANCE } from './instances';

const VIEWER: WorkspaceAccess = { role: 'viewer', actions: ['read'] };
const REVIEWER: WorkspaceAccess = { role: 'reviewer', actions: ['read', 'comment', 'review'] };
/** an owner whose page leaves out an action, as the server may: the actions decide */
const OWNER_WITHOUT_MERGE: WorkspaceAccess = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'manage', 'administer'],
};

describe('what a role allows', () => {
  it('comes from the actions, not the role', () => {
    expect(can(OWNER_WITHOUT_MERGE, 'merge')).toBe(false);
    expect(can(REVIEWER, 'review')).toBe(true);
    expect(missing(REVIEWER, ['comment', 'contribute', 'merge'])).toEqual(['contribute', 'merge']);
  });

  it('says why merging is refused, naming the owners-only rule when the workspace has it', () => {
    const editor: WorkspaceAccess = { role: 'editor', actions: ['read', 'contribute'] };
    expect(mergeRefusal(editor, { onlyOwnersMerge: true })).toBe(
      'Only owners can merge in this workspace, and you are an editor.',
    );
    expect(mergeRefusal(VIEWER, { onlyOwnersMerge: false })).toBe(
      'You are a viewer in this workspace, which does not let you merge.',
    );
    expect(mergeRefusal(REVIEWER, { onlyOwnersMerge: false })).not.toBeNull();
    expect(
      mergeRefusal({ role: 'editor', actions: ['merge'] }, { onlyOwnersMerge: false }),
    ).toBeNull();
  });
});

describe('the role note', () => {
  it('lists what this role cannot do on the page, in one sentence', () => {
    render(<RoleNote access={VIEWER} relevant={['comment', 'review', 'contribute']} />);
    expect(screen.getByTestId('role-note').textContent).toBe(
      'You are a viewer in this workspace, so you cannot comment, review change requests or change files, drafts and change requests here.',
    );
  });

  it('is not shown when the role allows everything the page offers', () => {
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
