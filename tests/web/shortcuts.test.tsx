// @vitest-environment jsdom
/** The keyboard shortcut sheet: "?" anywhere but in a text field, or from the person menu. */
import { fireEvent, render, screen, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { ADA, INSTANCE } from './instances';

async function openHome(): Promise<void> {
  fakeApi({ '/instance': INSTANCE, '/me': ADA, '/bootstrap': bootstrap });
  render(
    <MemoryRouter initialEntries={['/']}>
      <App />
    </MemoryRouter>,
  );
  // the page itself, not only the top bar: the app has settled into its signed-in shell
  await screen.findByTestId('home-compare');
}

describe('the keyboard shortcut sheet', () => {
  it('opens on "?" and lists the shortcuts a comparison and a sheet answer', async () => {
    await openHome();
    fireEvent.keyDown(document.body, { key: '?' });
    const sheet = await screen.findByRole('dialog', { name: 'Keyboard shortcuts' });
    expect(within(sheet).getByText('Next change')).toBeTruthy();
    expect(within(sheet).getByText('Previous change')).toBeTruthy();
    expect(sheet.textContent).toContain('Page Down');
  });

  it('leaves "?" typed in a text field alone', async () => {
    await openHome();
    const field = document.createElement('input');
    document.body.append(field);
    fireEvent.keyDown(field, { key: '?' });
    expect(screen.queryByRole('dialog', { name: 'Keyboard shortcuts' })).toBeNull();
    field.remove();
  });

  it('opens from the person menu', async () => {
    await openHome();
    fireEvent.click(screen.getByTestId('person-menu'));
    fireEvent.click(await screen.findByRole('button', { name: /Keyboard shortcuts/ }));
    expect(await screen.findByRole('dialog', { name: 'Keyboard shortcuts' })).toBeTruthy();
  });
});
