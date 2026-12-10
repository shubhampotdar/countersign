// @vitest-environment jsdom
/**
 * Creating a workspace from the home page: offered to everyone when the instance lets anyone
 * create one, and to administrators only otherwise, with the reason shown to everyone else.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { WORKSPACE_1 } from './fixtures/typed';
import { ADA, INSTANCE } from './instances';

const MEMBER = { ...ADA, id: 'grace', name: 'Grace Hopper', role: 'member' as const };
const MADE = { ...WORKSPACE_1.workspace, id: 9, name: 'Closing binder' };

function openHome(): void {
  render(
    <MemoryRouter initialEntries={['/']}>
      <App />
    </MemoryRouter>,
  );
}

describe('creating a workspace', () => {
  it('makes one with the name and description given, and opens it', async () => {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': MEMBER,
      '/bootstrap': bootstrap,
      '/workspaces': MADE,
      '/workspaces/9': { ...WORKSPACE_1, workspace: MADE },
    });
    openHome();
    fireEvent.click(await screen.findByRole('button', { name: 'New workspace' }));
    fireEvent.click(await screen.findByRole('button', { name: 'Create workspace' }));
    expect(await screen.findByText('Must not be empty.')).toBeTruthy();
    fireEvent.change(screen.getByLabelText('Name'), { target: { value: '  Closing binder ' } });
    fireEvent.change(screen.getByLabelText(/Description/), { target: { value: 'Q4 close' } });
    fireEvent.click(screen.getByRole('button', { name: 'Create workspace' }));
    await screen.findByRole('heading', { name: 'Closing binder' });
    expect(api.calls.find((c) => c.method === 'POST' && c.path === '/workspaces')?.body).toEqual({
      name: 'Closing binder',
      description: 'Q4 close',
    });
  });

  it('is refused with the reason when only administrators may create one', async () => {
    fakeApi({
      '/instance': { ...INSTANCE, workspaceCreation: 'admins' },
      '/me': MEMBER,
      '/bootstrap': bootstrap,
    });
    openHome();
    const button = await screen.findByRole('button', { name: 'New workspace' });
    expect(button.matches(':disabled')).toBe(true);
    const reason = document.getElementById(button.getAttribute('aria-describedby') ?? '');
    expect(reason?.textContent).toBe('Only administrators can create workspaces here.');
  });

  it('is offered to an administrator even then', async () => {
    fakeApi({
      '/instance': { ...INSTANCE, workspaceCreation: 'admins' },
      '/me': ADA,
      '/bootstrap': bootstrap,
    });
    openHome();
    await waitFor(async () =>
      expect(
        (await screen.findByRole('button', { name: 'New workspace' })).matches(':disabled'),
      ).toBe(false),
    );
  });
});
