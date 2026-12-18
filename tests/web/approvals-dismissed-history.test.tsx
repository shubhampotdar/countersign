// @vitest-environment jsdom
/**
 * Approvals dismissed (`cr.approvals_dismissed`) say why in the request's history: a new version
 * added after them, or the file's row key changed after them (round 24), so an author knows why
 * the approvals went. The words are the server's reason, with who changed the key when someone
 * did; an event saved before reasons were given was always a new version.
 */
import { render } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { ActivityEvent, EventData } from '../../src/shared/api/records';
import { describe as describeEvent } from '../../src/web/components/timeline/describe';
import { NOTIFICATION_WORDS } from '../../src/web/pages/notifications/notification-words';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ADA, PRIYA } from './instances';

function said(data: EventData, actorId: string | null): string {
  const event: ActivityEvent = {
    id: 1,
    workspaceId: 1,
    fileId: 1,
    crId: 5,
    type: 'cr.approvals_dismissed',
    actorId,
    data,
    createdAt: '2026-12-18T09:00:00.000Z',
  };
  const { container } = render(
    <MemoryRouter>
      <SessionProvider userId={PRIYA.id} account={null}>
        <KnownPeople users={{ [PRIYA.id]: PRIYA, [ADA.id]: ADA }}>
          {describeEvent(event)}
        </KnownPeople>
      </SessionProvider>
    </MemoryRouter>,
  );
  return container.textContent ?? '';
}

describe('approvals dismissed in a request’s history', () => {
  it('after the file’s row key was changed: says so, and who changed it', () => {
    expect(
      said({ users: [ADA.id], reason: 'The file’s row key was changed after approval.' }, PRIYA.id),
    ).toBe(
      `Approvals from ${ADA.name} were dismissed: the file’s row key was changed after approval, by ${PRIYA.name}.`,
    );
  });

  it('after a new version was added', () => {
    expect(said({ users: [ADA.id], reason: 'A new version was added after approval.' }, null)).toBe(
      `Approvals from ${ADA.name} were dismissed: a new version was added after approval.`,
    );
  });

  it('saved before reasons were given: a new version, the only cause then', () => {
    expect(said({ users: [ADA.id] }, null)).toBe(
      `Approvals from ${ADA.name} were dismissed: a new version was added after approval.`,
    );
  });

  it('is named in notification settings for both causes', () => {
    expect(NOTIFICATION_WORDS.approvals_dismissed).toBe(
      'Your approval is dismissed: a new version is added, or the file’s row key is changed',
    );
  });
});
