// @vitest-environment jsdom
/**
 * The merge page when something changed under it. Main moved: comparing again keeps a decision
 * only where the conflict still has the values it was made on; any other is dropped, said, and
 * decided again, so a decision never goes out against values nobody looked at. The request closed
 * elsewhere: the page loads again and no "Complete merge" is left to press.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { MergePreview } from '../../src/shared/api/change-requests';
import type { MergeConflict } from '../../src/shared/api/engine';
import { App } from '../../src/web/App';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import { INSTANCE, PRIYA } from './instances';

const OWNER = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const RATE: MergeConflict = {
  id: 'item|Assumptions|name:Cap',
  kind: 'item',
  sheet: 'Assumptions',
  location: 'name:Cap',
  label: 'Name Cap',
  description: 'Both changed what the name Cap points at.',
  base: { exists: true, text: '6.00%' },
  main: { exists: true, text: '6.10%' },
  branch: { exists: true, text: '6.25%' },
  options: [
    { key: 'main', label: 'Keep Main’s value' },
    { key: 'branch', label: 'Use the draft’s value' },
  ],
  allowCustom: false,
};
const OTHER: MergeConflict = {
  ...RATE,
  id: 'item|Assumptions|name:Exit',
  location: 'name:Exit',
  label: 'Name Exit',
};

function previewOf(conflicts: MergeConflict[]): MergePreview {
  return {
    mainMoved: true,
    checkingMergedFile: false,
    conflicts,
    unresolved: conflicts.length,
    stats: {},
    impact: null,
    writer: null,
    interactions: null,
    blockers: [],
    approvals: 1,
    required: 1,
    rule: null,
    notices: [],
  };
}

function open(answers: Record<string, unknown>): void {
  fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/change-requests/5': { ...crFixture, access: OWNER },
    ...answers,
  });
  render(
    <MemoryRouter initialEntries={['/cr/5/merge']}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
}

const merge = (): HTMLButtonElement => screen.getByTestId('complete-merge') as HTMLButtonElement;

describe('merging after Main moved', () => {
  it('drops a decision whose conflict changed, says so, and keeps one whose did not', async () => {
    let moved = false;
    open({
      '/change-requests/5/merge-preview': () =>
        previewOf(
          moved ? [{ ...RATE, main: { exists: true, text: '6.40%' } }, OTHER] : [RATE, OTHER],
        ),
      '/change-requests/5/merge': () => {
        moved = true;
        return failing(409, 'Main changed while you were deciding.', {
          code: 'conflict',
          reason: 'main_moved',
        })();
      },
    });
    const [first, second] = await screen.findAllByTestId('option-branch');
    fireEvent.click(first);
    fireEvent.click(second);
    await waitFor(() => expect(merge().disabled).toBe(false));
    fireEvent.click(merge());
    fireEvent.click(await screen.findByRole('button', { name: 'Compare again' }));
    const again = await screen.findByTestId('decide-again');
    expect(again.textContent).toContain('1 conflict you had decided changed');
    expect(merge().disabled).toBe(true);
  });
});

describe('merging a request closed elsewhere', () => {
  it('loads the page again: it says the request is closed and offers no merge', async () => {
    let closed = false;
    open({
      '/change-requests/5': () => ({
        ...crFixture,
        access: OWNER,
        cr: { ...crFixture.cr, status: closed ? 'closed' : 'open' },
      }),
      '/change-requests/5/merge-preview': previewOf([RATE]),
      '/change-requests/5/merge': () => {
        closed = true;
        return failing(409, 'This change request is closed.', {
          code: 'conflict',
          reason: 'request_not_open',
        })();
      },
    });
    fireEvent.click(await screen.findByTestId('option-branch'));
    await waitFor(() => expect(merge().disabled).toBe(false));
    fireEvent.click(merge());
    expect(await screen.findByText(/This change request is closed/)).toBeTruthy();
    await waitFor(() => expect(screen.queryByTestId('complete-merge')).toBeNull());
  });
});
