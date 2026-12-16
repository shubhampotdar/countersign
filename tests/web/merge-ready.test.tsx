// @vitest-environment jsdom
/**
 * Complete merge is pressable only while the preview on screen was worked out for the decisions the
 * page holds and says the merge would go through. Right after a decision the preview still shown is
 * the one from before it (asked again after a pause): the button waits for the new one, so a merge
 * is never sent on a merged file nobody checked.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { FakeCall } from './fake-api';
import type { MergeConflict } from '../../src/shared/api/engine';
import { App } from '../../src/web/App';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import { INSTANCE, PRIYA } from './instances';
import { forDecisions, previewAnswer, type PreviewParts } from './merge-preview-answer';

const OWNER = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const NOTE: MergeConflict = {
  id: 'item|Rent|note:B2',
  kind: 'item',
  sheet: 'Rent',
  location: 'note:B2',
  label: 'Note on B2',
  description: 'Both changed the note on B2.',
  base: { exists: true, text: 'Monthly, in euros' },
  main: { exists: true, text: 'Monthly, in euros, after tax' },
  branch: { exists: true, text: 'Monthly, in euros, before tax' },
  options: [
    { key: 'main', label: 'Keep Main’s' },
    { key: 'branch', label: 'Take the draft’s' },
  ],
  allowCustom: false,
};
const PARTS: PreviewParts = {
  mainVersionId: 50,
  draftVersionId: 60,
  mainMoved: true,
  checkingMergedFile: false,
  conflicts: [NOTE],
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
  notices: [],
};

function open(preview: unknown): FakeCall[] {
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/change-requests/5': { ...crFixture, access: OWNER },
    '/change-requests/5/merge-preview': preview,
    '/change-requests/5/merge': { ...crFixture.main, id: 52, number: 4 },
  });
  render(
    <MemoryRouter initialEntries={['/cr/5/merge']}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  return api.calls;
}

const merge = (): HTMLButtonElement => screen.getByTestId('complete-merge') as HTMLButtonElement;
/** Held, but still in the tab order: pressing it says why rather than doing nothing. */
const held = (): boolean => !merge().disabled && merge().getAttribute('aria-disabled') === 'true';
const merges = (calls: FakeCall[]): FakeCall[] =>
  calls.filter((c) => c.path === '/change-requests/5/merge');
const previews = (calls: FakeCall[]): FakeCall[] =>
  calls.filter((c) => c.path === '/change-requests/5/merge-preview');

describe('Complete merge waits for the preview of the decisions on the page', () => {
  it('decided and pressed at once: nothing is sent until the preview for that decision says ready', async () => {
    const calls = open(previewAnswer(PARTS));
    fireEvent.click(await screen.findByTestId('option-branch'));
    // the preview on screen is still the one from before the decision
    expect(held()).toBe(true);
    fireEvent.click(merge());
    expect(merges(calls)).toHaveLength(0);
    await waitFor(() => expect(merge().getAttribute('aria-disabled')).toBeNull());
    expect(previews(calls).at(-1)?.body).toEqual({
      resolutions: { [NOTE.id]: 'branch' },
      conflictsFrom: 0,
    });
  });

  it('held while the preview for the decisions says the merge would not go through yet', async () => {
    const calls = open((call: FakeCall) => ({
      ...previewAnswer(PARTS)(call),
      // the merged file is still being checked for these decisions: not ready, nothing to show
      ready: false,
    }));
    fireEvent.click(await screen.findByTestId('option-branch'));
    await waitFor(() => expect(previews(calls).length).toBeGreaterThan(1));
    await new Promise((resolve) => setTimeout(resolve, 50));
    expect(held()).toBe(true);
  });

  it('held while the preview answered is for other decisions than the page holds', async () => {
    const calls = open(() => forDecisions(PARTS, { [NOTE.id]: 'main' }));
    fireEvent.click(await screen.findByTestId('option-branch'));
    await waitFor(() => expect(previews(calls).length).toBeGreaterThan(1));
    await new Promise((resolve) => setTimeout(resolve, 50));
    expect(held()).toBe(true);
  });
});

describe('Complete merge while it waits', () => {
  it('says it is checking the merged file, stays in the tab order, and says why when pressed', async () => {
    const calls = open(previewAnswer(PARTS));
    fireEvent.click(await screen.findByTestId('option-branch'));
    expect(held()).toBe(true);
    expect(merge().textContent).toContain('Checking the merged file…');
    merge().focus();
    expect(document.activeElement).toBe(merge());
    fireEvent.click(merge());
    expect(merges(calls)).toHaveLength(0);
    expect(screen.getByTestId('merge-held-why').textContent).toMatch(/checked for these decisions/);
    await waitFor(() => expect(merge().textContent).toContain('Complete merge'));
  });

  it('pressed with a conflict undecided: says what is left to decide', async () => {
    open(previewAnswer(PARTS));
    await screen.findByTestId('option-branch');
    expect(merge().textContent).toContain('Complete merge');
    fireEvent.click(merge());
    expect(screen.getByTestId('merge-held-why').textContent).toMatch(/Decide 1 more conflict/);
  });

  it('the reason said follows the state: gone once Merge can go, never left out of date', async () => {
    open(previewAnswer(PARTS));
    await screen.findByTestId('option-branch');
    fireEvent.click(merge());
    expect(screen.getByTestId('merge-held-why').textContent).toMatch(/Decide 1 more conflict/);
    fireEvent.click(screen.getByTestId('option-branch'));
    expect(screen.getByTestId('merge-held-why').textContent).toMatch(/checked for these decisions/);
    await waitFor(() => expect(held()).toBe(false));
    expect(screen.getByTestId('merge-held-why').textContent).toBe('');
  });

  it('when the preview could not be worked out, says that, not what merging would do', async () => {
    let fail = false;
    open((call: FakeCall) =>
      fail ? failing(500, 'Something went wrong on the server.')() : previewAnswer(PARTS)(call),
    );
    await screen.findByTestId('option-branch');
    fail = true;
    fireEvent.click(screen.getByTestId('option-branch'));
    await waitFor(() => expect(screen.queryByText(/Something went wrong/)).not.toBeNull());
    fireEvent.click(merge());
    const why = screen.getByTestId('merge-held-why').textContent ?? '';
    expect(why).toMatch(/preview could not be worked out/);
    expect(why).not.toMatch(/Merging creates/);
  });

  it('a preview whose answer could not be read: never "may or may not have gone through"', async () => {
    let broken = false;
    open((call: FakeCall) =>
      broken
        ? new Response('<html>Bad gateway</html>', { status: 502 })
        : previewAnswer(PARTS)(call),
    );
    await screen.findByTestId('option-branch');
    broken = true;
    fireEvent.click(screen.getByTestId('option-branch'));
    await waitFor(() => expect(screen.queryByRole('alert')).not.toBeNull());
    expect(document.body.textContent).not.toMatch(/may or may not/);
  });
});
