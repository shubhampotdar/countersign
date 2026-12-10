// @vitest-environment jsdom
/**
 * Every page names the people it shows from its own answer. On a real server the session knows
 * only you, so a page that looked people up anywhere else would call an active member "Someone no
 * longer here". Each route is opened with its saved answer and must not.
 */
import { render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { UNKNOWN_PERSON } from '../../src/web/people';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import evidence from './fixtures/change-requests-20-evidence.json';
import search from './fixtures/change-requests-search.json';
import cr5 from './fixtures/change-requests-5.json';
import draft5 from './fixtures/drafts-5.json';
import since from './fixtures/files-1-since-1.json';
import file1 from './fixtures/files-1.json';
import version14 from './fixtures/versions-14-view.json';
import workspace1 from './fixtures/workspaces-1.json';
import { INSTANCE, PRIYA } from './instances';

/** As a real server answers: the session's people are you alone. */
const SIGNED_IN = { ...bootstrap, users: bootstrap.users.filter((user) => user.id === PRIYA.id) };

const ANSWERS = {
  '/instance': INSTANCE,
  '/me': PRIYA,
  '/bootstrap': SIGNED_IN,
  '/me/notifications/unread-count': { unread: 0 },
  '/workspaces/1': workspace1,
  '/files/1': file1,
  '/files/1/since/1': since,
  '/versions/14/view': version14,
  '/drafts/5': draft5,
  '/change-requests/5': cr5,
  '/change-requests/20/evidence': evidence,
  '/change-requests': search,
};

const ROUTES: Array<[string, string]> = [
  ['/w/1', workspace1.workspace.name],
  ['/f/1', file1.file.name],
  ['/f/1/since/1', 'What changed since'],
  ['/v/14', 'version 4'],
  ['/d/5', draft5.draft.name],
  ['/cr/5', cr5.cr.title],
  ['/cr/5/changes', cr5.cr.title],
  ['/cr/20/evidence', evidence.changeRequest.title],
  ['/search', search.items[0].title],
];

describe('names on every page', () => {
  it.each(ROUTES)('%s names everyone it shows', async (path, loaded) => {
    fakeApi(ANSWERS);
    render(
      <MemoryRouter initialEntries={[path]}>
        <App />
      </MemoryRouter>,
    );
    await screen.findAllByText(loaded, { exact: false }, { timeout: 5000 });
    // names inside the page load with it; give lazy parts a moment
    await waitFor(() => expect(document.body.textContent).not.toContain('Loading'), {
      timeout: 3000,
    }).catch(() => undefined);
    expect(document.body.textContent).not.toContain(UNKNOWN_PERSON);
  });
});
