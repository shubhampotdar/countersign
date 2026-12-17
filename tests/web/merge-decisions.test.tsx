// @vitest-environment jsdom
/**
 * The merge page's answers about decisions: a decision the server refuses is shown on its own
 * conflict, and what the merge will lose or simplify is repeated beside the merge button.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { MergeConflict } from '../../src/shared/api/engine';
import { App } from '../../src/web/App';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import engineSaid from './fixtures/engine-self-check-failed.json';
import { INSTANCE, PRIYA } from './instances';
import { previewAnswer, type PreviewParts } from './merge-preview-answer';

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
    { key: 'main', label: 'Keep Main’s rows', lines: ['Row 4: Unit 101A'] },
    { key: 'branch', label: 'Use the draft’s rows', lines: ['Row 4: Unit 102'] },
  ],
  allowCustom: false,
};
/** a cell both changed, where a value of one's own may be typed */
const CELL: MergeConflict = {
  id: 'cell|Sheet1|6|2',
  kind: 'cell',
  sheet: 'Sheet1',
  location: 'B6',
  description: 'Both changed this cell.',
  base: { exists: true, text: '2024-01-01' },
  main: { exists: true, text: '2024-02-01' },
  branch: { exists: true, text: '2024-03-01' },
  options: [
    { key: 'main', label: 'Keep Main’s' },
    { key: 'branch', label: 'Use the draft’s' },
  ],
  allowCustom: true,
};
/** the engine's words for a date it will not guess (engine/xlsx/merge-cells.ts) */
const NOT_GUESSED =
  'The value typed for Sheet1!B6: “3/4/2024” could be 2024-03-04 or 2024-04-03, and a date is not guessed: type it as 2024-03-04 or 2024-04-03.';
const LOST = 'Merging keeps everything: no part of either file is lost.';

function openMerge(answer: () => Response, conflict: MergeConflict = ROWS): void {
  const preview: PreviewParts = {
    mainVersionId: 50,
    draftVersionId: 60,
    mainMoved: true,
    combineWords: null,
    checkingMergedFile: false,
    conflicts: [conflict],
    unresolved: 1,
    stats: null,
    notCarried: null,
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
    '/change-requests/5/merge-preview': previewAnswer(preview),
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

/** Presses Complete merge once the preview for the decisions made says the merge would go through. */
async function pressMerge(): Promise<void> {
  const button = (await screen.findByTestId('complete-merge')) as HTMLButtonElement;
  await waitFor(() => expect(button.getAttribute('aria-disabled')).toBeNull());
  fireEvent.click(button);
}

describe('deciding conflicts on the merge page', () => {
  it('shows a refused decision on its own conflict, until another is chosen', async () => {
    openMerge(
      failing(400, 'That decision is not one of the choices.', {
        code: 'invalid_request',
        fields: [{ path: `resolutions.${ROWS.id}`, message: 'Pick Main’s rows or the draft’s.' }],
      }),
    );
    fireEvent.click(await screen.findByTestId('option-branch'));
    await pressMerge();
    const card = screen.getByTestId('conflict');
    const refusal = await within(card).findByRole('alert');
    expect(refusal.textContent).toBe('Pick Main’s rows or the draft’s.');
    fireEvent.click(within(card).getByTestId('option-main'));
    expect(within(card).queryByRole('alert')).toBeNull();
  });

  it('a value of one’s own the engine will not read: its words on that conflict, the typing kept, the merge held until it changes', async () => {
    openMerge(failing(400, NOT_GUESSED, { code: 'invalid_request' }), CELL);
    const box = (await screen.findByTestId('custom-input')) as HTMLInputElement;
    fireEvent.change(box, { target: { value: '3/4/2024' } });
    await pressMerge();
    const card = screen.getByTestId('conflict');
    const refusal = await within(card).findByRole('alert');
    expect(refusal.textContent).toBe(NOT_GUESSED);
    expect(box.value).toBe('3/4/2024');
    expect(box.getAttribute('aria-describedby')).toBe(refusal.id);
    expect(screen.getByTestId('complete-merge').getAttribute('aria-disabled')).toBe('true');
    fireEvent.change(box, { target: { value: '2024-03-04' } });
    expect(within(card).queryByRole('alert')).toBeNull();
    await waitFor(() =>
      expect(screen.getByTestId('complete-merge').getAttribute('aria-disabled')).toBeNull(),
    );
  });

  it('a merge refused by the engine’s self-check, in the server’s words: kept beside the button, which is held', async () => {
    // as the server words it (server/workflow/refusals.ts, selfCheckRefusal)
    const words = `The merged file fails its self-check: ${engineSaid.residue[0]}. Main is not changed. ${engineSaid.wayThrough}`;
    openMerge(
      failing(409, words, {
        code: 'conflict',
        reason: 'self_check_failed',
        residue: engineSaid.residue,
      }),
      { ...ROWS, allowCustom: false },
    );
    fireEvent.click(await screen.findByTestId('option-branch'));
    await pressMerge();
    const here = await screen.findByTestId('merge-refused-here');
    expect(here.textContent).toContain(engineSaid.residue[0]);
    expect(here.textContent).toContain(engineSaid.wayThrough);
    expect(screen.getByTestId('complete-merge').getAttribute('aria-disabled')).toBe('true');
  });

  it('points at the merge notices from beside the merge button, without repeating them there', async () => {
    openMerge(() => new Response('{}'));
    const footer = await screen.findByTestId('merge-footer');
    expect(footer.textContent).not.toContain(LOST);
    const link = within(footer).getByTestId('footer-notices').querySelector('a');
    const notices = document.getElementById(link?.getAttribute('href')?.slice(1) ?? '');
    expect(notices?.textContent).toContain(LOST);
  });
});
