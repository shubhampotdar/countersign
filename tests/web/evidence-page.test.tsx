// @vitest-environment jsdom
/** The evidence pack page, rendered in the app shell against a fake server. */
import { render, screen, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { fakeApi } from './fake-api';
import { DEMO_INSTANCE, PRIYA } from './instances';
import bootstrap from './fixtures/bootstrap.json';
import evidence from './fixtures/change-requests-20-evidence.json';

describe('the evidence page', () => {
  it('links its breadcrumb to the workspace the change request is in', async () => {
    // request 20 is in the second workspace, Bayview
    fakeApi({
      '/instance': DEMO_INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      '/change-requests/20/evidence': evidence,
    });
    render(
      <MemoryRouter initialEntries={['/cr/20/evidence']}>
        <App />
      </MemoryRouter>,
    );
    const trail = within(await screen.findByRole('navigation', { name: 'Breadcrumb' }));
    const workspace = await trail.findByRole('link', { name: 'Bayview Medical Portfolio' });
    expect(workspace.getAttribute('href')).toBe('/w/2');
  });
});
