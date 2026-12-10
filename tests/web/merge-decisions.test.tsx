// @vitest-environment jsdom
/**
 * The merge page's answers about decisions: a decision the server refuses is shown on its own
 * conflict, and what the merge will lose or simplify is repeated beside the merge button.
 */
import { fireEvent, render, screen, within } from '@testing-library/react';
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
const ROWS: MergeConflict = {
  id: 'rowreplace|Rent Roll|4|6',
  kind: 'row-replace',
  sheet: 'Rent Roll',
  location: '4:6',
  description: 'Both replaced rows 4 to 6.',
  base: { exists: true, text: 'Row 4: Unit 101' },
  main: { exists: true, text: 'Row 4: Unit 101A' },
  branch: { exists: true, text: 'Row 4: Unit 102' },
  options: [
    { key: 'main', label: 'Keep Main’s rows' },
    { key: 'branch', label: 'Use the draft’s rows' },
  ],
  allowCustom: false,
};
const LOST = 'Merging keeps everything: no part of either file is lost.';

function openMerge(answer: () => Response): void {
  const preview: MergePreview = {
    mainVersionId: 50,
    draftVersionId: 60,
    mainMoved: true,
    checkingMergedFile: false,
    conflicts: [ROWS],
    unresolved: 1,
    stats: {},
    impact: null,
    writer: null,
    interactions: null,
    blockers: [],
    approvals: 1,
    required: 1,
    rule: null,
    notices: [LOST],
  };
  fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/change-requests/5': { ...crFixture, access: OWNER },
    '/change-requests/5/merge-preview': preview,
    '/change-requests/5/merge': answer,
  });
  render(
    <MemoryRouter initialEntries={['/cr/5/merge']}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
}

describe('deciding conflicts on the merge page', () => {
  it('shows a refused decision on its own conflict, until another is chosen', async () => {
    openMerge(
      failing(400, 'That decision is not one of the choices.', {
        code: 'invalid',
        fields: [{ path: `resolutions.${ROWS.id}`, message: 'Pick Main’s rows or the draft’s.' }],
      }),
    );
    fireEvent.click(await screen.findByTestId('option-branch'));
    fireEvent.click(await screen.findByTestId('complete-merge'));
    const card = screen.getByTestId('conflict');
    const refusal = await within(card).findByRole('alert');
    expect(refusal.textContent).toBe('Pick Main’s rows or the draft’s.');
    fireEvent.click(within(card).getByTestId('option-main'));
    expect(within(card).queryByRole('alert')).toBeNull();
  });

  it('repeats the merge notices beside the merge button', async () => {
    openMerge(() => new Response('{}'));
    const footer = await screen.findByTestId('merge-footer');
    expect(footer.textContent).toContain(LOST);
  });
});
