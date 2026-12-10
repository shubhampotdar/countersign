// @vitest-environment jsdom
/**
 * A returned copy says how far its version stamp can be trusted: signed by this installation and
 * unchanged, present but not verifiable, or from another file (and so ignored).
 */
import { fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { PlacedCopy } from '../../src/shared/api/files';
import { PlaceCopyModal } from '../../src/web/components/PlaceCopy';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import { PLACED } from './placed';

const STAMP = { downloadedAt: '2026-12-02T09:00:00.000Z', downloadedBy: 'Priya Raman' };

async function placed(answer: PlacedCopy): Promise<HTMLElement> {
  fakeApi({ '/files/2/place': answer });
  render(
    <MemoryRouter>
      <ToastProvider>
        <PlaceCopyModal
          fileId={2}
          kind="xlsx"
          userId="priya"
          mayChangeOthersDrafts={false}
          onClose={() => undefined}
        />
      </ToastProvider>
    </MemoryRouter>,
  );
  const input = document.querySelector('input[type="file"]');
  if (!input) throw new Error('no file input');
  fireEvent.change(input, { target: { files: [new File(['x'], 'Model.xlsx')] } });
  return screen.findByTestId('stamp-state');
}

describe('the stamp of a returned copy', () => {
  it('says a stamp this installation signed was checked', async () => {
    const state = await placed({ ...PLACED, how: 'stamp', stamp: { ...STAMP, verified: true } });
    expect(state.textContent).toContain('Stamp verified');
  });

  it('warns that a stamp it could not check may have been changed', async () => {
    const state = await placed({ ...PLACED, how: 'stamp', stamp: { ...STAMP, verified: false } });
    expect(state.textContent).toContain('Stamp not verified');
    expect(state.textContent).toMatch(/changed by hand or made before stamps were signed/);
  });

  it('does not present a stamp it could not check as recognised', async () => {
    await placed({ ...PLACED, how: 'stamp', stamp: { ...STAMP, verified: false } });
    const origin = screen.getByTestId('place-origin');
    // not the verified look, and no claim that the comparison is against what was sent
    expect(origin.classList.contains('verified')).toBe(false);
    expect(origin.textContent).not.toContain('so the comparison is against what was sent');
    expect(origin.textContent).toContain('says it was downloaded from');
  });

  it('presents a checked stamp as recognised', async () => {
    await placed({ ...PLACED, how: 'stamp', stamp: { ...STAMP, verified: true } });
    const origin = screen.getByTestId('place-origin');
    expect(origin.classList.contains('verified')).toBe(true);
    expect(origin.textContent).toContain('so the comparison is against what was sent');
  });

  it('names a stamp from another file, which was ignored', async () => {
    const state = await placed({
      ...PLACED,
      foreignStamp: { fileName: 'Other model.xlsx', label: 'Main version 2' },
    });
    expect(state.textContent).toContain('Stamp from another file');
    expect(state.textContent).toContain('Other model.xlsx');
  });

  it('says when there is no stamp at all', async () => {
    const state = await placed(PLACED);
    expect(state.textContent).toContain('No stamp');
  });

  it('with a stamp from another file, does not say the file has no stamp', async () => {
    await placed({
      ...PLACED,
      similarity: 0.8,
      foreignStamp: { fileName: 'Other model.xlsx', label: 'Main version 2' },
    });
    const origin = screen.getByTestId('place-origin');
    expect(origin.textContent).not.toContain('No version stamp');
    expect(origin.textContent).toContain('stamp is from another file');
    expect(origin.textContent).toContain('80% of its cells match');
  });

  it('when nothing matches, says it may be another document rather than offering a best guess', async () => {
    await placed({ ...PLACED, similarity: 0.001 });
    const origin = screen.getByTestId('place-origin');
    expect(origin.textContent).not.toContain('Best guess');
    expect(origin.textContent).toContain('None of its cells match');
  });
});
