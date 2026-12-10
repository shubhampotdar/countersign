// @vitest-environment jsdom
/**
 * A read copy is held for an hour, once: opening it as a draft after that answers 409
 * `copy_expired`, and the dialog says so and goes back to choosing the file.
 */
import { fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { PlaceCopyModal } from '../../src/web/components/PlaceCopy';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi } from './fake-api';
import { PLACED } from './placed';

describe('opening a read copy as a draft too late', () => {
  it('says why and asks for the copy again', async () => {
    const EXPIRED = 'This copy was read more than an hour ago. Upload it again.';
    fakeApi({
      '/files/2/place': PLACED,
      '/files/2/place/draft': failing(409, EXPIRED, {
        code: 'conflict',
        reason: 'copy_expired',
      }),
    });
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
    fireEvent.click(await screen.findByTestId('place-open'));
    expect(await screen.findByText(EXPIRED)).toBeTruthy();
    expect(screen.queryByTestId('place-result')).toBeNull();
  });
});
