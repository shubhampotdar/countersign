// @vitest-environment jsdom
/**
 * Review probe P7: the "session ended" dialog was a lazy chunk with no error boundary around it,
 * so a chunk that could not be fetched took the page down. It is now in the main bundle; what is
 * left to check is that the dialog failing in any way still leaves the page under it standing.
 */
import { act, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it, vi } from 'vitest';
import type { Me } from '../../src/shared/api/identity';
import { App } from '../../src/web/App';
import { request } from '../../src/web/api/client';
import { failing, fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';

vi.mock('../../src/web/identity/SessionEndedDialog', () => ({
  SessionEndedDialog: (): never => {
    throw new TypeError('The dialog could not be drawn');
  },
}));

const ADA: Me = {
  id: 'ada',
  name: 'Ada Lovelace',
  email: 'ada@example.com',
  title: 'Controller',
  team: 'Finance',
  initials: 'AL',
  color: '#2b55a3',
  role: 'admin',
  createdAt: '2026-12-10T09:30:00.000Z',
};

describe('P7 the session-ended dialog fails', () => {
  it('leaves the page the person was working on standing', async () => {
    fakeApi({
      '/instance': {
        name: 'Countersign',
        version: '1.0.0',
        commit: null,
        demo: false,
        setupRequired: false,
        emailEnabled: true,
        maxUploadBytes: 50_000_000,
      },
      '/me': ADA,
      '/bootstrap': bootstrap,
      '/drafts/1/close': failing(401, 'Your session has ended.'),
    });
    render(
      <MemoryRouter initialEntries={['/']}>
        <App />
      </MemoryRouter>,
    );
    await screen.findByRole('heading', { name: 'Workspaces' });
    const quiet = vi.spyOn(console, 'error').mockImplementation(() => undefined);
    let thrown: unknown = null;
    try {
      await act(async () => {
        await request('/drafts/1/close', { method: 'POST' }).catch(() => undefined);
        await new Promise((done) => setTimeout(done, 100));
      });
    } catch (e) {
      thrown = e;
    }
    quiet.mockRestore();
    expect({
      thrown: thrown instanceof Error ? thrown.message.slice(0, 60) : thrown,
      pageStillThere: screen.queryByRole('heading', { name: 'Workspaces' }) !== null,
      bodyText: (document.body.textContent ?? '').length > 0,
    }).toEqual({ thrown: null, pageStillThere: true, bodyText: true });
    expect(screen.getByRole('alert').textContent).toContain('reload the page to sign in again');
  });
});
