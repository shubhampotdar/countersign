/**
 * Runs before every test file. In files that opt into jsdom, unmount what each test rendered,
 * which Testing Library only does by itself when Vitest's globals are on (they are off here), and
 * put back any global a test replaced (the fake server in fake-api.ts replaces `fetch`), and
 * start the next test on an empty tab: what the app keeps (merge decisions, edits) outlasts a
 * page, so one test's would otherwise be found by the next.
 * Files on Node have no `document` and skip it.
 *
 * Waiting does not hang on the machine's clock. Testing Library's waits (waitFor, findBy…) keep
 * watching the page for 10 s, not 1, so a busy machine is not taken for a page that never
 * answered; and with fake timers on they move the page's time themselves, through the hook
 * Testing Library has for Jest's fake timers, so they last as long as the page's own work. Timers
 * a test leaves are cleared after it, so a case cut short leaves nothing for the next.
 *
 * jsdom also lacks a few browser features the app uses; they get the smallest stand-ins that
 * keep their effect on the page: a modal `<dialog>` opens and closes, scrolling moves, and
 * bringing something into view does nothing.
 */
import { afterEach, vi } from 'vitest';

/** A modal dialog opening and closing: only whether it is open is kept. */
function openDialog(this: HTMLDialogElement): void {
  this.open = true;
}
function closeDialog(this: HTMLDialogElement): void {
  this.open = false;
}

/** Bringing an element into view: jsdom lays nothing out, so there is nowhere to scroll. */
function scrollIntoView(): void {}

/** Scrolling an element: remember where to, and tell listeners, as a browser does. */
function scrollElementTo(this: Element, options?: ScrollToOptions | number): void {
  if (typeof options === 'object' && options.top !== undefined) this.scrollTop = options.top;
  if (typeof options === 'object' && options.left !== undefined) this.scrollLeft = options.left;
  this.dispatchEvent(new Event('scroll'));
}

/**
 * Testing Library sees fake timers as on when `jest` is there and `setTimeout` has a clock (as
 * Vitest's fakes do), and then moves them with `jest.advanceTimersByTime`: here, Vitest's.
 */
const fakeTimersHook = {
  advanceTimersByTime: (ms: number): void => {
    vi.advanceTimersByTime(ms);
  },
};

if (typeof document !== 'undefined') {
  Object.assign(globalThis, { jest: fakeTimersHook });
  const { configure } = await import('@testing-library/react');
  configure({ asyncUtilTimeout: 10_000 });
  const dialog = HTMLDialogElement.prototype;
  dialog.showModal ??= openDialog;
  dialog.close ??= closeDialog;
  Element.prototype.scrollTo ??= scrollElementTo;
  Element.prototype.scrollIntoView ??= scrollIntoView;
  window.scrollTo = () => undefined;
}

afterEach(async () => {
  if (typeof document === 'undefined') return;
  const { cleanup } = await import('@testing-library/react');
  cleanup();
  vi.clearAllTimers();
  vi.useRealTimers();
  vi.unstubAllGlobals();
  const { freshTab } = await import('./storage-modes');
  freshTab();
});
