// @vitest-environment jsdom
/**
 * A control never lets go of the focus to show that it is working: disabling a focused control
 * drops the focus to the page. While busy a button stays focused, says it is busy (aria-busy,
 * aria-disabled), ignores further presses, says what it is doing, and the start and the end are
 * announced. No control in the web is disabled because work is under way: the guard finds any
 * `disabled` that reads a busy state.
 */
import { readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';
import { act, fireEvent, render, screen } from '@testing-library/react';
import { describe, expect, it, vi } from 'vitest';
import { BusyButton } from '../../src/web/components/BusyButton';
import { DownloadButton } from '../../src/web/components/DownloadButton';
import { ToastProvider } from '../../src/web/toast';

function filesUnder(dir: string): string[] {
  return readdirSync(dir, { withFileTypes: true }).flatMap((entry) => {
    const at = path.join(dir, entry.name);
    if (entry.isDirectory()) return filesUnder(at);
    return entry.name.endsWith('.tsx') ? [at] : [];
  });
}

/**
 * `disabled={…}` reading a busy state (`busy`, `form.busy`, `pending`, an outcome being checked),
 * on one line or across several.
 */
const DISABLED_WHILE_BUSY =
  /(?<![-\w])disabled=\{[^}]*\b(busy|pending|deciding|loading|sending|checking)\b/g;

describe('no control is disabled to show work', () => {
  it('finds none in the web', () => {
    const found = filesUnder('src/web').flatMap((file) => {
      const text = readFileSync(file, 'utf8');
      return [...text.matchAll(DISABLED_WHILE_BUSY)].map(
        (m) => `${file}:${text.slice(0, m.index).split('\n').length}`,
      );
    });
    expect(found).toEqual([]);
  });

  it.each([
    ['disabled={!title.trim() || busy}', true],
    ['disabled={form.busy}', true],
    ['disabled={\n  !count ||\n  busy\n}', true],
    ["disabled={outcome.state === 'checking'}", true],
    ['disabled={!title.trim()}', false],
    ['aria-disabled={busy}', false],
  ])('would find %j: %s', (code, found) => {
    expect([...code.matchAll(DISABLED_WHILE_BUSY)].length > 0).toBe(found);
  });
});

describe('a pressed button that is working', () => {
  it('keeps the focus, says it is busy and what it is doing, and ignores another press', () => {
    const pressed = vi.fn();
    const { rerender } = render(
      <BusyButton busy={false} busyLabel="Saving…" failed={false} onClick={pressed}>
        Save
      </BusyButton>,
    );
    const button = screen.getByRole('button', { name: 'Save' });
    button.focus();
    fireEvent.click(button);
    expect(pressed).toHaveBeenCalledTimes(1);
    rerender(
      <BusyButton busy busyLabel="Saving…" failed={false} onClick={pressed}>
        Save
      </BusyButton>,
    );
    expect(document.activeElement).toBe(button);
    expect(button.getAttribute('aria-busy')).toBe('true');
    expect(button.getAttribute('aria-disabled')).toBe('true');
    expect(button.hasAttribute('disabled')).toBe(false);
    expect(button.textContent).toBe('Saving…');
    expect(screen.getByRole('status').textContent).toBe('Saving…');
    fireEvent.click(button);
    expect(pressed).toHaveBeenCalledTimes(1);
    rerender(
      <BusyButton busy={false} busyLabel="Saving…" failed={false} onClick={pressed}>
        Save
      </BusyButton>,
    );
    expect(document.activeElement).toBe(button);
    expect(screen.getByRole('status').textContent).toBe('Finished.');
  });

  it('a submit button pressed again while busy sends nothing more', () => {
    const submitted = vi.fn((event: { preventDefault: () => void }) => event.preventDefault());
    render(
      <form onSubmit={submitted}>
        <BusyButton type="submit" busy>
          Send
        </BusyButton>
      </form>,
    );
    fireEvent.click(screen.getByRole('button', { name: 'Send' }));
    expect(submitted).not.toHaveBeenCalled();
  });

  it('a download keeps the focus while the file arrives', async () => {
    const arriving: { resolve?: (file: File) => void } = {};
    const get = (): Promise<File> =>
      new Promise((resolve) => {
        arriving.resolve = resolve;
      });
    render(
      <ToastProvider>
        <DownloadButton get={get} label="Download Model.xlsx, version 3">
          Download
        </DownloadButton>
      </ToastProvider>,
    );
    const button = screen.getByRole('button', { name: 'Download Model.xlsx, version 3' });
    button.focus();
    fireEvent.click(button);
    expect(document.activeElement).toBe(button);
    expect(button.getAttribute('aria-busy')).toBe('true');
    fireEvent.click(button);
    URL.createObjectURL = vi.fn(() => 'blob:x');
    URL.revokeObjectURL = vi.fn();
    await act(async () => {
      arriving.resolve?.(new File(['x'], 'Model.xlsx'));
      await Promise.resolve();
    });
    expect(document.activeElement).toBe(button);
  });
});
