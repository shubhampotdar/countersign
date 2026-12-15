// @vitest-environment jsdom
/**
 * A file larger than the server takes is refused before it is sent, with its size and the limit,
 * instead of uploading it to be refused by the server or a proxy (review of B3).
 */
import { fireEvent, render, screen } from '@testing-library/react';
import { describe, expect, it, vi } from 'vitest';
import { FileDrop } from '../../src/web/components/FileDrop';
import { InstanceContext } from '../../src/web/identity/IdentityProvider';
import { acceptFor } from '../../src/engine/browser';
import { INSTANCE } from './instances';

function choose(bytes: number): () => void {
  const onFiles = vi.fn();
  render(
    <InstanceContext.Provider value={{ ...INSTANCE, maxUploadBytes: 2 * 1024 * 1024 }}>
      <FileDrop accept={acceptFor('xlsx')} inputTestId="pick" onFiles={onFiles}>
        Drop a file
      </FileDrop>
    </InstanceContext.Provider>,
  );
  const file = new File(['x'], 'Model.xlsx');
  Object.defineProperty(file, 'size', { value: bytes });
  fireEvent.change(screen.getByTestId('pick'), { target: { files: [file] } });
  return onFiles;
}

describe('choosing a file to upload', () => {
  it('refuses a file over the server’s limit, saying both sizes', () => {
    const onFiles = choose(3_500_000);
    expect(onFiles).not.toHaveBeenCalled();
    expect(screen.getByRole('alert').textContent).toMatch(/Model\.xlsx is 3\.\d MB[\s\S]*2\.0 MB/);
  });

  it('passes on a file within the limit', () => {
    const onFiles = choose(500_000);
    expect(onFiles).toHaveBeenCalled();
    expect(screen.queryByRole('alert')).toBeNull();
  });
});
