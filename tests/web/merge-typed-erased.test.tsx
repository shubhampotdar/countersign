// @vitest-environment jsdom
/**
 * A typed final value is a decision only while it holds something: an empty box is not "decided",
 * and typing then erasing gives back the choice made before typing, rather than dropping it.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { MergeConflict } from '../../src/shared/api/engine';
import { App } from '../../src/web/App';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import { INSTANCE, PRIYA } from './instances';
import { previewAnswer, type PreviewParts } from './merge-preview-answer';

const OWNER = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const RATE: MergeConflict = {
  id: 'cell|Inputs|B5',
  kind: 'cell',
  sheet: 'Inputs',
  location: 'B5',
  label: 'Rate',
  description: 'Both changed B5.',
  base: { exists: true, text: '6%' },
  main: { exists: true, text: '6.1%' },
  branch: { exists: true, text: '6.2%' },
  options: [
    { key: 'base', label: 'Starting point' },
    { key: 'main', label: 'Keep Main’s' },
    { key: 'branch', label: 'Take the draft’s' },
  ],
  allowCustom: true,
};
const PARTS: PreviewParts = {
  mainVersionId: 50,
  draftVersionId: 60,
  mainMoved: true,
  combineWords: null,
  checkingMergedFile: false,
  conflicts: [RATE],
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

async function openPage(): Promise<HTMLElement> {
  fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/change-requests/5': { ...crFixture, access: OWNER },
    '/change-requests/5/merge-preview': previewAnswer(PARTS),
  });
  render(
    <MemoryRouter initialEntries={['/cr/5/merge']}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  return screen.findByTestId('conflict');
}

const typeIn = (card: HTMLElement, text: string): void => {
  fireEvent.change(within(card).getByTestId('custom-input'), { target: { value: text } });
};

describe('a typed final value', () => {
  it('typed then erased with nothing chosen before: not decided', async () => {
    const card = await openPage();
    typeIn(card, '7');
    typeIn(card, '');
    expect(within(card).queryByText('decided')).toBeNull();
    expect(card.className).not.toContain('decided');
    expect(screen.getByTestId('decided-count').textContent).toBe('0 of 1 decided');
  });

  it('typed then erased after a choice: the earlier choice is back', async () => {
    const card = await openPage();
    fireEvent.click(within(card).getByTestId('choose-branch'));
    typeIn(card, '7');
    expect(within(card).getByTestId('choose-branch').getAttribute('aria-pressed')).toBe('false');
    typeIn(card, '');
    await waitFor(() =>
      expect(within(card).getByTestId('choose-branch').getAttribute('aria-pressed')).toBe('true'),
    );
    expect(screen.getByTestId('decided-count').textContent).toBe('1 of 1 decided');
  });
});
