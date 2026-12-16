// @vitest-environment jsdom
/**
 * A cut list read to its end on the evidence page is checked against the digest the signed pack
 * gives for it (`cutDigests`): the pack's own first entries and every page fetched, by each entry's
 * hash. It says it matched, how many entries cut short could not be checked, or that it did not
 * match; and, while pages are still to fetch, that it is not checked yet.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { entryHash, listDigest } from '../../src/shared/api/evidence-digest';
import { App } from '../../src/web/App';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import evidence from './fixtures/change-requests-20-evidence.json';
import { DEMO_INSTANCE, PRIYA } from './instances';

const decidedBy = { id: 'priya', name: 'Priya Shah', title: 'Analyst' };

function decided(n: number): Record<string, unknown> {
  return {
    id: `cell|Inputs|B${n}`,
    kind: 'cell',
    location: `B${n}`,
    label: null,
    problem: `Both changed B${n}.`,
    startingPoint: '1',
    main: '2',
    draft: '3',
    decision: 'main',
    decidedBy,
    decidedAt: evidence.generatedAt,
  };
}

const LIST = '/change-requests/20/evidence/list?section=conflicts';

/** The evidence page for a pack showing the first of `all` conflicts, the rest a page away. */
async function openWith(
  all: Record<string, unknown>[],
  served: Record<string, unknown>[] = all,
  clipped: number[] = [],
): Promise<void> {
  const hashes = await Promise.all(all.map((entry) => entryHash(entry)));
  const page = (from: number): Record<string, unknown> => ({
    section: 'conflicts',
    from,
    count: all.length,
    entries: from === 0 ? served.slice(0, 1) : served.slice(1),
    hashes: from === 0 ? hashes.slice(0, 1) : hashes.slice(1),
    clipped: clipped.filter((i) => (from === 0 ? i < 1 : i >= 1)).map((i) => i - from),
  });
  fakeApi({
    '/instance': DEMO_INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/change-requests/20/evidence': {
      ...evidence,
      conflicts: served.slice(0, 1),
      cut: { conflicts: all.length },
      cutDigests: { conflicts: await listDigest(hashes) },
    },
    [`${LIST}&from=0`]: page(0),
    [`${LIST}&from=1`]: page(1),
  });
  render(
    <MemoryRouter initialEntries={['/cr/20/evidence']}>
      <App />
    </MemoryRouter>,
  );
  await screen.findByTestId('evidence-conflicts');
}

const checkSays = (): string | null =>
  screen.queryByTestId('evidence-checked-conflicts')?.textContent ?? null;

describe('a cut list read to its end', () => {
  it('is checked against the signed record, and says it matched', async () => {
    await openWith([decided(1), decided(2), decided(3)]);
    expect(checkSays()).toBeNull();
    fireEvent.click(screen.getByTestId('evidence-more-conflicts'));
    await waitFor(() =>
      expect(checkSays()).toBe(
        'Checked: all 3 conflicts decided match the signed record of this pack.',
      ),
    );
  });

  it('says how many entries cut short could not be checked', async () => {
    await openWith([decided(1), decided(2), decided(3)], undefined, [2]);
    fireEvent.click(screen.getByTestId('evidence-more-conflicts'));
    await waitFor(() =>
      expect(checkSays()).toBe(
        'Checked: all 3 conflicts decided match the signed record of this pack, except 1 cut short (“…”), whose whole text is not here to check.',
      ),
    );
  });

  it('says so, as an alert, when an entry fetched is not as the pack signed it', async () => {
    const all = [decided(1), decided(2), decided(3)];
    await openWith(all, [all[0], all[1], { ...all[2], decision: 'draft' }]);
    fireEvent.click(screen.getByTestId('evidence-more-conflicts'));
    await waitFor(() => expect(checkSays()).toContain('do not match the signed record'));
    expect(screen.getByTestId('evidence-checked-conflicts').getAttribute('role')).toBe('alert');
  });
});
