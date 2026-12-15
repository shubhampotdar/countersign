// @vitest-environment jsdom
/**
 * A new version keeps the file's own kind: an .xlsm draft takes only .xlsm, an .xlsx draft only
 * .xlsx. The picker offers only that extension, and a file of the other kind (dropped, or picked
 * with the picker's filter off) is named before anything is sent, with the way on.
 */
import { fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { kindFromName } from '../../src/engine/browser';
import { UploadCard } from '../../src/web/pages/draft/UploadCard';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { unavailable } from './unavailable';

function card(fileName: string): void {
  const kind = kindFromName(fileName) ?? 'xlsx';
  render(
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <UploadCard
            draftId={9}
            headVersionId={44}
            kind={kind}
            fileName={fileName}
            onDone={() => undefined}
          />
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>,
  );
}

function choose(name: string): void {
  fireEvent.change(screen.getByTestId('upload-input'), {
    target: { files: [new File(['x'], name)] },
  });
}

describe('the picker offers the file’s own extension only', () => {
  it.each([
    ['Macro budget.xlsm', '.xlsm'],
    ['Model.xlsx', '.xlsx'],
    ['Lease.DOCX', '.docx'],
  ])('%s takes %s', (fileName, accept) => {
    fakeApi({ '/bootstrap': bootstrap });
    card(fileName);
    expect((screen.getByTestId('upload-input') as HTMLInputElement).accept).toBe(accept);
  });
});

describe('a file of the other kind', () => {
  it.each([
    [
      'Macro budget.xlsm',
      'Model.xlsx',
      'Model.xlsx is .xlsx, and Macro budget.xlsm is .xlsm: a new version must be .xlsm too. Save it as .xlsm in Excel, or choose another file.',
    ],
    [
      'Model.xlsx',
      'Macro budget.xlsm',
      'Macro budget.xlsm is .xlsm, and Model.xlsx is .xlsx: a new version must be .xlsx too. Save it as .xlsx in Excel, or choose another file.',
    ],
  ])('on %s: %s is named before anything is sent', (fileName, picked, words) => {
    const api = fakeApi({ '/bootstrap': bootstrap });
    card(fileName);
    choose(picked);
    expect(screen.getByTestId('upload-other-kind').textContent).toBe(words);
    const send = screen.getByTestId('upload-submit');
    expect(unavailable(send)).toBe(true);
    fireEvent.click(send);
    expect(api.calls.some((c) => c.path === '/drafts/9/versions')).toBe(false);
  });

  it('goes once a file of the right kind is chosen', () => {
    fakeApi({ '/bootstrap': bootstrap });
    card('Macro budget.xlsm');
    choose('Model.xlsx');
    choose('Macro budget v2.XLSM');
    expect(screen.queryByTestId('upload-other-kind')).toBeNull();
    expect(unavailable(screen.getByTestId('upload-submit'))).toBe(false);
  });
});

describe('the server finds the other kind inside the file', () => {
  it('says so in the card, and the same file is not offered to send again', async () => {
    const WORDS =
      'This file is a macro workbook (.xlsm) inside, and Model.xlsx is a plain workbook (.xlsx).';
    fakeApi({
      '/bootstrap': bootstrap,
      '/drafts/9/versions': failing(422, WORDS, {
        code: 'file_kind_mismatch',
        extensions: { file: 'xlsx', upload: 'xlsm' },
      }),
    });
    card('Model.xlsx');
    choose('Renamed.xlsx');
    fireEvent.click(screen.getByTestId('upload-submit'));
    const said = await screen.findByTestId('upload-refused');
    expect(said.textContent).toContain(WORDS);
    expect(unavailable(screen.getByTestId('upload-submit'))).toBe(true);
  });
});
