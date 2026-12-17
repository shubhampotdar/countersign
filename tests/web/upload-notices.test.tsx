// @vitest-environment jsdom
/**
 * What reading a file could not represent (content the engine does not compare, tracked changes
 * read as accepted) is said where the file arrives and on its version's page, and stays on screen.
 */
import { fireEvent, render, screen, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { UploadCard } from '../../src/web/pages/draft/UploadCard';
import { AddFileModal } from '../../src/web/pages/workspace/AddFileModal';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import filePage from './fixtures/files-1.json';
import { CR_5 } from './fixtures/typed';
import { INSTANCE, PRIYA } from './instances';

const TRACKED =
  'This document has tracked changes (32 insertions and 4 deletions, by pavel). They are compared and merged as if accepted.';

function inShell(element: React.ReactElement): void {
  render(
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          {element}
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>,
  );
}

function choose(testId: string, name: string): void {
  fireEvent.change(screen.getByTestId(testId), { target: { files: [new File(['x'], name)] } });
}

describe('notices where a file arrives', () => {
  it('stay on the draft after a new version is uploaded', async () => {
    fakeApi({
      '/bootstrap': bootstrap,
      '/drafts/9/versions': { ...CR_5.head, notices: [TRACKED] },
    });
    inShell(
      <UploadCard
        draftId={9}
        headVersionId={44}
        kind="docx"
        fileName="Model.docx"
        onDone={() => undefined}
      />,
    );
    choose('upload-input', 'Lease.docx');
    fireEvent.click(screen.getByTestId('upload-submit'));
    expect((await screen.findByTestId('notices')).textContent).toContain(TRACKED);
  });

  it('keep the new-file dialog open until read', async () => {
    let closed = false;
    fakeApi({
      '/bootstrap': bootstrap,
      '/workspaces/1/files': { ...filePage.file, notices: [TRACKED] },
    });
    inShell(
      <AddFileModal
        workspaceId={1}
        onClose={() => {
          closed = true;
        }}
        onDone={() => undefined}
      />,
    );
    choose('add-file-input', 'Lease.docx');
    fireEvent.click(screen.getByTestId('add-file-submit'));
    const dialog = await screen.findByRole('dialog');
    expect((await within(dialog).findByTestId('notices')).textContent).toContain(TRACKED);
    expect(closed).toBe(false);
    expect(within(dialog).getByRole('link', { name: /Open the file/ })).toBeTruthy();
  });
});

describe('the version page', () => {
  it('says what reading the version could not represent', async () => {
    const version = { ...CR_5.head, fileId: filePage.file.id, notices: [TRACKED] };
    fakeApi({
      '/instance': INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      [`/versions/${version.id}`]: version,
      [`/versions/${version.id}/view`]: { kind: 'docx', version, model: { blocks: [] } },
      [`/files/${filePage.file.id}`]: filePage,
    });
    render(
      <MemoryRouter initialEntries={[`/v/${version.id}`]}>
        <App />
      </MemoryRouter>,
    );
    expect((await screen.findByTestId('notices')).textContent).toContain(TRACKED);
  });
});
