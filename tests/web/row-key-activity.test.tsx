// @vitest-environment jsdom
/**
 * A sheet's key column chosen, changed or cleared (`file.row_key`) is on the file's activity, in
 * words. It is said to be saved, not used: comparisons match rows by what they hold until the
 * engine matches by a column (E5), and say so themselves when one does.
 */
import { render } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { ActivityEvent, EventData } from '../../src/shared/api/records';
import { describe as describeEvent } from '../../src/web/components/timeline/describe';
import { iconFor } from '../../src/web/components/timeline/icons';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { PRIYA } from './instances';

function said(data: EventData): string {
  const event: ActivityEvent = {
    id: 1,
    workspaceId: 1,
    fileId: 1,
    crId: null,
    type: 'file.row_key',
    actorId: PRIYA.id,
    data,
    createdAt: '2026-12-17T09:00:00.000Z',
  };
  const { container } = render(
    <MemoryRouter>
      <SessionProvider userId={PRIYA.id} account={null}>
        <KnownPeople users={{ [PRIYA.id]: PRIYA }}>{describeEvent(event)}</KnownPeople>
      </SessionProvider>
    </MemoryRouter>,
  );
  return container.textContent ?? '';
}

describe('a sheet’s key column on the file’s activity', () => {
  it('chosen', () => {
    expect(said({ sheet: 'Invoices', column: 1, previousColumn: null })).toBe(
      `${PRIYA.name} saved column A as the column to match the rows of Invoices by`,
    );
  });

  it('changed', () => {
    expect(said({ sheet: 'Invoices', column: 3, previousColumn: 1 })).toBe(
      `${PRIYA.name} saved column C as the column to match the rows of Invoices by, in place of column A`,
    );
  });

  it('cleared', () => {
    expect(said({ sheet: 'Invoices', column: null, previousColumn: 1 })).toBe(
      `${PRIYA.name} cleared column A, saved as the column to match the rows of Invoices by`,
    );
  });

  it('has its own mark, not the one for any edit', () => {
    expect(iconFor('file.row_key')).not.toBe(iconFor('something.else'));
  });
});
