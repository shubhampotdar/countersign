// @vitest-environment jsdom
/**
 * The merge page's opening words promise only what its conflicts offer: typing the final value is
 * mentioned where a conflict takes a typed value, and never where every one only offers its sides.
 */
import { render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { MergePreview } from '../../src/shared/api/change-requests';
import { forDecisions } from './merge-preview-answer';
import type { MergeConflict } from '../../src/shared/api/engine';
import { App } from '../../src/web/App';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import { INSTANCE, PRIYA } from './instances';

const OWNER = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const NAME: MergeConflict = {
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
const ROWS: MergeConflict = {
  ...NAME,
  id: 'rowreplace|Rent Roll|4|6',
  kind: 'row-replace',
  sheet: 'Rent Roll',
  location: '4:6',
  label: undefined,
  // a replace conflict never takes a typed value, whatever it says
  allowCustom: true,
};
const CELL: MergeConflict = {
  ...NAME,
  id: 'cell|Assumptions|B4',
  kind: 'cell',
  location: 'B4',
  label: undefined,
  allowCustom: true,
};

function previewOf(conflicts: MergeConflict[]): MergePreview {
  return forDecisions(
    {
      mainVersionId: 50,
      draftVersionId: 60,
      mainMoved: true,
      checkingMergedFile: false,
      conflicts,
      unresolved: conflicts.length,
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
    },
    {},
  );
}

async function openingWords(conflicts: MergeConflict[]): Promise<string> {
  fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/change-requests/5': { ...crFixture, access: OWNER },
    '/change-requests/5/merge-preview': previewOf(conflicts),
  });
  render(
    <MemoryRouter initialEntries={['/cr/5/merge']}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  const words = await screen.findByText(/changed after this draft started/);
  return words.textContent ?? '';
}

describe('the merge page’s opening words', () => {
  it('offer no typing where no conflict takes a typed value', async () => {
    const words = await openingWords([NAME, ROWS]);
    expect(words).toContain('For each item below, choose which version to keep.');
    expect(words).not.toMatch(/type/);
  });

  it('offer typing where every conflict takes a typed value', async () => {
    const words = await openingWords([CELL]);
    expect(words).toContain('choose which version to keep, or type the final value.');
  });

  it('say typing is only where its box is shown when some conflicts take it', async () => {
    const words = await openingWords([NAME, CELL]);
    expect(words).toContain(
      'choose which version to keep; where a box is shown, you can type the final value instead.',
    );
  });
});
