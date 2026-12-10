// @vitest-environment jsdom
/**
 * What is typed, when the browser's storage works, is full, or throws on any access. Inside the
 * page it is kept the same in all three. Across a reload only storage keeps it: when storage
 * refuses, the place where the person is typing says so before they lose anything, and never
 * while storage works. Another person on the browser never sees it, in any mode.
 */
import { fireEvent, render, screen } from '@testing-library/react';
import type { ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { NewComment } from '../../src/web/components/Comments';
import { MentionScope } from '../../src/web/components/mentions/MentionScope';
import { NOT_KEPT } from '../../src/web/components/NotKeptNote';
import { KEPT, keepFor, readKept, writeKept } from '../../src/web/kept';
import { ToastProvider } from '../../src/web/toast';
import { freshTab, reloadTab, STORAGE_MODES, storedText } from './storage-modes';

const ANCHOR = { sheet: 'Rent', r: 3, c: 2, addr: 'B3' };
const TEXT = 'B3 should be 4.2%';

function Box(): ReactElement {
  return (
    <MemoryRouter>
      <ToastProvider>
        <MentionScope workspaceId={1}>
          <NewComment crId={5} anchor={ANCHOR} onChanged={() => undefined} />
        </MentionScope>
      </ToastProvider>
    </MemoryRouter>
  );
}
const box = (): HTMLTextAreaElement => screen.getByTestId('new-comment') as HTMLTextAreaElement;

describe.each(STORAGE_MODES)('with storage %s', (mode) => {
  const storageWorks = mode === 'working';

  it('a comment being typed is kept inside the page, and the note says so only if a reload would lose it', () => {
    freshTab(mode);
    keepFor('priya');
    const first = render(<Box />);
    fireEvent.change(box(), { target: { value: TEXT } });
    expect(screen.queryByText(NOT_KEPT) !== null).toBe(!storageWorks);
    // another page of the app and back, without a reload
    first.unmount();
    render(<Box />);
    expect(box().value).toBe(TEXT);
  });

  it('across a reload: kept when storage works; when it does not, the note had said so', () => {
    freshTab(mode);
    keepFor('priya');
    const first = render(<Box />);
    fireEvent.change(box(), { target: { value: TEXT } });
    first.unmount();
    reloadTab();
    keepFor('priya');
    render(<Box />);
    expect(box().value).toBe(storageWorks ? TEXT : '');
  });

  it('is nobody else’s on the browser, before and after a reload', () => {
    freshTab(mode);
    keepFor('priya');
    writeKept(KEPT.review(5), TEXT);
    keepFor('marcus');
    expect(readKept(KEPT.review(5))).toBe('');
    reloadTab();
    keepFor('marcus');
    expect(readKept(KEPT.review(5))).toBe('');
  });

  it('what a person forgot (by sending it, or signing out) does not come back from storage', () => {
    freshTab(mode);
    keepFor('priya');
    writeKept(KEPT.review(5), TEXT);
    writeKept(KEPT.review(5), '');
    expect(readKept(KEPT.review(5))).toBe('');
    reloadTab();
    keepFor('priya');
    expect(readKept(KEPT.review(5))).toBe('');
    expect(storedText()).not.toContain(TEXT);
  });
});
