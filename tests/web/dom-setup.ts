/**
 * Runs before every test file. In files that opt into jsdom, unmount what each test rendered,
 * which Testing Library only does by itself when Vitest's globals are on (they are off here), and
 * put back any global a test replaced (the fake server in fake-api.ts replaces `fetch`).
 * Files on Node have no `document` and skip it.
 *
 * jsdom also lacks a few browser features the app uses; they get the smallest stand-ins that
 * keep their effect on the page: a modal `<dialog>` opens and closes, and scrolling moves.
 */
import { afterEach, vi } from 'vitest';

/** A modal dialog opening and closing: only whether it is open is kept. */
function openDialog(this: HTMLDialogElement): void {
  this.open = true;
}
function closeDialog(this: HTMLDialogElement): void {
  this.open = false;
}

/** Scrolling an element: remember where to, and tell listeners, as a browser does. */
function scrollElementTo(this: Element, options?: ScrollToOptions | number): void {
  if (typeof options === 'object' && options.top !== undefined) this.scrollTop = options.top;
  this.dispatchEvent(new Event('scroll'));
}

if (typeof document !== 'undefined') {
  const dialog = HTMLDialogElement.prototype;
  dialog.showModal ??= openDialog;
  dialog.close ??= closeDialog;
  Element.prototype.scrollTo ??= scrollElementTo;
  window.scrollTo = () => undefined;
}

afterEach(async () => {
  if (typeof document === 'undefined') return;
  const { cleanup } = await import('@testing-library/react');
  cleanup();
  vi.unstubAllGlobals();
});
