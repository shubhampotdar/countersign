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
 * A ref for an element that replaces the control focus was on (Approve becoming "You approved"):
 * as it is put on the page, it takes the focus that control lost when it went.
 */
export function takeLostFocus(element: HTMLElement | null): void {
  if (element) focusIfLost(element);
}
