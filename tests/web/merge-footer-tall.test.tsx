// @vitest-environment jsdom
/**
 * The merge page's footer with a long list of what the merge would not carry. The footer stays in
 * view at the bottom, so it holds only the button, the count decided and one line per list, linked
 * to the list in the page; never the list itself, which on a long merge would cover the page. Its
 * height is capped on every width. (The browser suite measures it at 1440×900.)
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { render, screen, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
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
const NOT_CARRIED = Array.from({ length: 41 }, (_, i) => `Fill colour of Model!B${i + 1}`);
const NOTICES = ['Rows on Data were lined up by position.', 'The workbook was not recalculated.'];
const PARTS: PreviewParts = {
  mainVersionId: 50,
  draftVersionId: 60,
  mainMoved: true,
  combineWords: null,
  checkingMergedFile: false,
  conflicts: [],
  unresolved: 0,
  stats: null,
  notCarried: NOT_CARRIED,
  notCarriedCount: 122,
  impact: null,
  writer: null,
  interactions: null,
  blockers: [],
  approvals: 1,
  required: 1,
  rule: null,
  notices: NOTICES,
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
  return screen.findByTestId('merge-footer');
}

describe('the merge footer with a long list', () => {
  it('says each list in one line, linked to the list in the page, which it does not hold', async () => {
    const footer = await openPage();
    expect(within(footer).queryAllByRole('listitem')).toHaveLength(0);
    const notCarried = within(footer).getByTestId('footer-not-carried');
    expect(notCarried.textContent).toBe('122 things would not be carried: see the list.');
    const list = document.getElementById(
      notCarried.querySelector('a')?.getAttribute('href')?.slice(1) ?? '',
    );
    expect(list).not.toBeNull();
    expect(footer.contains(list)).toBe(false);
    expect(within(list as HTMLElement).getAllByRole('listitem')).toHaveLength(41);
    const notes = within(footer).getByTestId('footer-notices');
    expect(notes.textContent).toBe('2 things to know before merging: see them at the top.');
    const top = document.getElementById(
      notes.querySelector('a')?.getAttribute('href')?.slice(1) ?? '',
    );
    expect(top?.textContent).toContain(NOTICES[0]);
  });

  it('is capped in height on every width, and scrolls within itself past that', () => {
    const css = readFileSync(path.join(__dirname, '../../src/web/styles/conflicts.css'), 'utf8');
    const rule = /\.merge-footer\s*\{([^}]*)\}/.exec(css)?.[1] ?? '';
    expect(rule).toMatch(/max-height:\s*min\(\s*40vh/);
    expect(rule).toMatch(/overflow-y:\s*auto/);
  });
});
