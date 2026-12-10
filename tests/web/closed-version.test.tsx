// @vitest-environment jsdom
/**
 * A version added while its change request was closed is on the timeline too; it says so, since
 * nothing about it was reviewed or checked then. Which ones those were is worked back from the
 * request's status now, as the loaded events always run up to the newest.
 */
import { render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { ActivityEvent, RequestStatus } from '../../src/shared/api/records';
import { Conversation } from '../../src/web/components/timeline/Timeline';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { CR_5 } from './fixtures/typed';

let nextId = 1;
function event(type: string, data: ActivityEvent['data'] = {}): ActivityEvent {
  const id = nextId++;
  return {
    id,
    workspaceId: 1,
    fileId: 1,
    crId: 5,
    type,
    actorId: 'marcus',
    data,
    createdAt: `2026-12-10T09:00:${String(id).padStart(2, '0')}.000Z`,
  };
}

function show(events: ActivityEvent[], status: RequestStatus): void {
  fakeApi({ '/bootstrap': bootstrap });
  render(
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <KnownPeople users={CR_5.users}>
            <Conversation
              events={events}
              threads={[]}
              status={status}
              onChanged={() => undefined}
              onJump={() => undefined}
              canWrite={false}
            />
          </KnownPeople>
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>,
  );
}

const WHILE_CLOSED = 'while this was closed';

describe('a version added while the change request was closed', () => {
  it('says it came while the request was closed, and not for versions before or after', () => {
    show(
      [
        event('cr.version_added', { number: 2, source: 'upload' }),
        event('cr.closed'),
        event('cr.version_added', { number: 3, source: 'upload' }),
        event('cr.reopened'),
        event('cr.version_added', { number: 4, source: 'upload' }),
      ],
      'open',
    );
    const lines = screen.getAllByText(/draft\s+version/).map((n) => n.closest('.tl-item'));
    const said = lines.map((line) => line?.textContent?.includes(WHILE_CLOSED));
    expect(said).toEqual([false, true, false]);
  });

  it('knows from a request closed now, though the close is on a page not loaded', () => {
    show([event('cr.version_added', { number: 5, source: 'upload' })], 'closed');
    expect(document.body.textContent).toContain(WHILE_CLOSED);
  });
});
