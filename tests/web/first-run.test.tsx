// @vitest-environment jsdom
/**
 * The home page of an install with no workspaces yet (or of someone in none): it says what to do
 * first, instead of an empty list.
 */
import { render, screen, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { ADA, INSTANCE } from './instances';

const EMPTY = { ...bootstrap, workspaces: [], workspacesNextCursor: null, examples: [] };
const MEMBER = { ...ADA, id: 'grace', name: 'Grace Hopper', role: 'member' as const };

function openHome(instance: typeof INSTANCE, me: typeof ADA): void {
  fakeApi({ '/instance': instance, '/me': me, '/bootstrap': EMPTY });
  render(
    <MemoryRouter initialEntries={['/']}>
      <App />
    </MemoryRouter>,
  );
}

describe('the first run', () => {
  it('walks an administrator through the first workspace', async () => {
    openHome(INSTANCE, ADA);
    const start = await screen.findByTestId('first-run');
    expect(within(start).getByRole('heading', { name: 'Start with a workspace' })).toBeTruthy();
    expect(within(start).getByRole('button', { name: 'Create a workspace' })).toBeTruthy();
    expect(start.textContent).toMatch(/Add a file[\s\S]*Invite/);
  });

  it('tells someone who may not create one to ask for an invitation', async () => {
    openHome({ ...INSTANCE, workspaceCreation: 'admins' }, MEMBER);
    const start = await screen.findByTestId('first-run');
    expect(start.textContent).toContain('You are not in any workspace yet');
    expect(within(start).queryByRole('button', { name: 'Create a workspace' })).toBeNull();
  });
});
