// @vitest-environment jsdom
/**
 * The version page comparing two versions (R5): each version's details come from the light
 * GET /versions/:id, and a workbook is drawn from windows of the two versions, so neither whole
 * workbook is fetched. A document's redline still needs both whole documents.
 */
import { render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { diffDocs } from '../../src/engine/docx/diff';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { App } from '../../src/web/App';
import { fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import file1 from './fixtures/files-1.json';
import version14 from './fixtures/versions-14-view.json';
import { INSTANCE, PRIYA } from './instances';

const LATER = { ...version14.version, id: 14, number: 4 };
const EARLIER = { ...version14.version, id: 12, number: 2 };
/** the engine's own answers for two empty versions, as the server sends them */
const WORKBOOK_DIFF = diffWorkbooks({ sheets: [] }, { sheets: [] });
const DOCUMENT_DIFF = diffDocs({ blocks: [] }, { blocks: [] });

function open(kind: 'xlsx' | 'docx'): FakeCall[] {
  const { calls } = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/me/notifications/unread-count': { unread: 0 },
    '/files/1': { ...file1, file: { ...file1.file, kind } },
    '/versions/14': LATER,
    '/versions/12': EARLIER,
    '/versions/12/compare/14': kind === 'xlsx' ? WORKBOOK_DIFF : DOCUMENT_DIFF,
    '/versions/14/view': {
      kind,
      version: LATER,
      model: kind === 'xlsx' ? { sheets: [] } : { blocks: [] },
    },
    '/versions/12/view': {
      kind,
      version: EARLIER,
      model: kind === 'xlsx' ? { sheets: [] } : { blocks: [] },
    },
  });
  render(
    <MemoryRouter initialEntries={['/v/14?compare=12']}>
      <App />
    </MemoryRouter>,
  );
  return calls;
}

describe('comparing two versions on the version page', () => {
  it('a workbook: says which versions, and fetches neither whole workbook', async () => {
    const calls = open('xlsx');
    await waitFor(() =>
      expect(screen.getByRole('heading', { level: 1 }).textContent).toContain(
        'compared with version 2',
      ),
    );
    await waitFor(() => expect(screen.queryByText('Comparing…')).toBeNull());
    expect(calls.filter((c) => c.path.endsWith('/view'))).toEqual([]);
  });

  it('a document: its redline still has both whole documents', async () => {
    const calls = open('docx');
    await waitFor(() =>
      expect(screen.getByRole('heading', { level: 1 }).textContent).toContain(
        'compared with version 2',
      ),
    );
    await waitFor(() => expect(screen.queryByText('Comparing…')).toBeNull());
    expect(
      calls
        .filter((c) => c.path.endsWith('/view'))
        .map((c) => c.path)
        .toSorted(),
    ).toEqual(['/versions/12/view', '/versions/14/view']);
  });
});
