// @vitest-environment jsdom
/** The About page: which server this is, and the key its evidence packs are signed with. */
import { fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { ADA, INSTANCE } from './instances';

function openAt(path: string): void {
  fakeApi({ '/instance': INSTANCE, '/me': ADA, '/bootstrap': bootstrap });
  render(
    <MemoryRouter initialEntries={[path]}>
      <App />
    </MemoryRouter>,
  );
}

describe('the About page', () => {
  it('names the version and the evidence key in full', async () => {
    openAt('/about');
    const about = await screen.findByTestId('about');
    expect(about.textContent).toContain(INSTANCE.version);
    expect(about.textContent).toContain(INSTANCE.evidenceKey.keyId);
    expect(about.textContent).toMatch(/files up to \d/);
  });

  it('is reached from the person menu', async () => {
    openAt('/');
    fireEvent.click(await screen.findByRole('button', { name: /Ada Lovelace/ }));
    fireEvent.click(await screen.findByRole('link', { name: /About/ }));
    expect(await screen.findByTestId('about')).toBeTruthy();
  });
});
