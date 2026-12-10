// @vitest-environment jsdom
/**
 * Names come from the record on screen (a page's `users`), not only from the session's short
 * list, and someone neither knows is shown as such: never a blank, never an id.
 */
import { render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { User } from '../../src/shared/api/records';
import { Person } from '../../src/web/components/ui';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';

const PAVEL: User = {
  id: 'pavel',
  name: 'Pavel Novak',
  title: 'Counsel',
  team: 'Legal',
  initials: 'PN',
  color: '#5b4bb7',
};

function show(element: React.ReactElement): void {
  fakeApi({ '/bootstrap': { ...bootstrap, users: [] } });
  render(
    <MemoryRouter>
      <SessionProvider userId="priya" account={null}>
        {element}
      </SessionProvider>
    </MemoryRouter>,
  );
}

describe('a person’s name', () => {
  it('comes from the page’s record when the session does not know them', () => {
    show(
      <KnownPeople users={{ pavel: PAVEL }}>
        <Person id="pavel" />
      </KnownPeople>,
    );
    expect(screen.getByText('Pavel Novak')).toBeTruthy();
  });

  it('cannot be shown where the page has not said who its people are', () => {
    expect(() => show(<Person id="priya" />)).toThrow(/outside KnownPeople/);
  });

  it('reads as someone unknown, never as their id, when nothing names them', () => {
    show(
      <KnownPeople users={{}}>
        <Person id="usr_7f3a" />
      </KnownPeople>,
    );
    expect(document.body.textContent).not.toContain('usr_7f3a');
    expect(screen.getByText('Someone no longer here')).toBeTruthy();
  });
});
