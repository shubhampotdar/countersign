// @vitest-environment jsdom
/**
 * A download button's accessible name says which file it saves, and which version: a list of
 * "Download" buttons read out one after another is otherwise a list of the same word. The name
 * starts with the words on the button, so speaking them still presses it.
 */
import { render, screen } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import { DownloadButton, VersionDownload } from '../../src/web/components/DownloadButton';
import { ToastProvider } from '../../src/web/toast';

describe('a download button’s name', () => {
  it('a version’s file: its words, the file and the version', () => {
    render(
      <ToastProvider>
        <VersionDownload version={{ id: 7, number: 3 }} fileName="Model.xlsx" words="Download" />
      </ToastProvider>,
    );
    expect(screen.getByRole('button').getAttribute('aria-label')).toBe(
      'Download: Model.xlsx, version 3',
    );
    expect(screen.getByRole('button').textContent).toContain('Download');
  });

  it('a file that is not a version: its words and what it is', () => {
    render(
      <ToastProvider>
        <DownloadButton
          get={() => Promise.reject(new Error('no'))}
          label="Export as CSV: audit log"
        >
          Export as CSV
        </DownloadButton>
      </ToastProvider>,
    );
    expect(screen.getByRole('button', { name: 'Export as CSV: audit log' })).toBeTruthy();
  });
});
