// @vitest-environment jsdom
/**
 * Lists that grow with use come with their first part and a cursor for the rest: none stops
 * silently there. Counts are the whole list's (`totals`), and "Show more" loads the rest.
 */
import { fireEvent, render, screen, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import workspace from './fixtures/workspaces-1.json';
import { INSTANCE, PRIYA } from './instances';

function openAt(path: string, answers: Record<string, unknown>): void {
  fakeApi({ '/instance': INSTANCE, '/me': PRIYA, ...answers });
  render(
    <MemoryRouter initialEntries={[path]}>
      <App />
    </MemoryRouter>,
  );
}

describe('lists with more than their first page', () => {
  it('the home page loads the rest of your workspaces', async () => {
    const [first] = bootstrap.workspaces;
    const later = { ...first, id: 77, name: 'Archive 2019' };
    openAt('/', {
      '/bootstrap': { ...bootstrap, workspaces: [first], workspacesNextCursor: 'w2' },
      '/workspaces?cursor=w2': { items: [later], nextCursor: null },
    });
    await screen.findByText(first.name);
    expect(screen.queryByText('Archive 2019')).toBeNull();
    fireEvent.click(screen.getByRole('button', { name: 'Show more' }));
    expect(await screen.findByText('Archive 2019')).toBeTruthy();
    expect(screen.queryByRole('button', { name: 'Show more' })).toBeNull();
  });

  it('a workspace counts all its files and loads the rest', async () => {
    const [file] = workspace.files;
    const later = { ...file, id: 88, name: 'Later file.xlsx' };
    openAt('/w/1', {
      '/bootstrap': bootstrap,
      '/workspaces/1': {
        ...workspace,
        files: [file],
        filesNextCursor: 'f2',
        totals: { files: 2, openRequests: 1, mergedRequests: 0, closedRequests: 0 },
      },
      '/workspaces/1/files?cursor=f2': { items: [later], nextCursor: null, users: {} },
    });
    const tab = await screen.findByRole('tab', { name: /Files/ });
    expect(within(tab).getByText('2')).toBeTruthy();
    expect(screen.queryByText('Later file.xlsx')).toBeNull();
    fireEvent.click(screen.getByRole('button', { name: 'Show more' }));
    expect(await screen.findByText('Later file.xlsx')).toBeTruthy();
    expect(screen.queryByRole('button', { name: 'Show more' })).toBeNull();
  });
});
