/**
 * Where focus goes when the control that had it was disabled or removed by what it did: the
 * browser drops it to `<body>`, and a keyboard or screen reader user would start again from the
 * top of the page. Focus is put back on a usable element where the person was, and only when it
 * was lost, so focus the person moved on purpose is never taken from them.
 */

/** Focus is on nothing in particular: the page itself. */
function focusLost(): boolean {
  const focused = document.activeElement;
  return focused === null || focused === document.body;
}

function usable(element: Element | null | undefined): element is HTMLElement {
  return element instanceof HTMLElement && element.isConnected && !element.matches(':disabled');
}

/** Focuses the first usable element given, when focus was lost. */
export function focusIfLost(...candidates: (Element | null | undefined)[]): void {
  if (!focusLost()) return;
  candidates.find(usable)?.focus();
}

/**
 * A ref for an element that replaces the control focus was on (Approve becoming "You approved"),
 * or that says why it was refused: as it is put on the page, it takes the focus that control lost.
 * It looks again once the update is done, for a control disabled or removed in the same update.
 */
export function takeLostFocus(element: HTMLElement | null): void {
  if (!element) return;
  focusIfLost(element);
  queueMicrotask(() => focusIfLost(element));
}

/**
 * A ref for words that say why something was refused, where a way on may also be offered: they
 * take lost focus only if nothing else took it once the update was done, so a way on that takes
 * it (a "Load the page again" button) comes first.
 */
export function takeFocusLeftLost(element: HTMLElement | null): void {
  if (element) queueMicrotask(() => focusIfLost(element));
}
