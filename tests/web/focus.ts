/**
 * Where focus is after an action that removes or disables the control that had it. A browser
 * moves focus off a control the moment it is disabled, to `<body>`; jsdom leaves it there, so
 * `browserLikeFocus` does what the browser does, and `expectFocusOn` asserts focus is on a named,
 * visible, usable element, never on `<body>`.
 */
import { screen, waitFor, type ByRoleMatcher } from '@testing-library/react';
import { afterEach, beforeEach, expect } from 'vitest';

/** For the tests of a file: a focused control that becomes disabled loses focus, as in a browser. */
export function browserLikeFocus(): void {
  let watcher: MutationObserver | null = null;
  beforeEach(() => {
    watcher = new MutationObserver((changes) => {
      for (const change of changes) {
        const target = change.target;
        if (target === document.activeElement && target instanceof HTMLButtonElement) {
          // jsdom will not blur a disabled control: enabled for the moment it takes
          if (target.disabled) {
            target.disabled = false;
            target.blur();
            target.disabled = true;
          }
        }
      }
    });
    watcher.observe(document.body, {
      attributes: true,
      attributeFilter: ['disabled'],
      subtree: true,
    });
  });
  afterEach(() => watcher?.disconnect());
}

function described(element: Element | null): string {
  if (!element || element === document.body) return '<body>';
  return `<${element.tagName.toLowerCase()}> “${element.textContent?.trim().slice(0, 40) ?? ''}”`;
}

/**
 * Focus lands, and stays, on the visible, usable element of `role` named `name` (found as a
 * screen reader would: hidden elements are not found).
 */
export async function expectFocusOn(role: ByRoleMatcher, name: string | RegExp): Promise<void> {
  await waitFor(() => {
    const focused = document.activeElement;
    expect(focused, 'focus fell to <body>').not.toBe(document.body);
    expect(focused, described(focused)).toBe(screen.getByRole(role, { name }));
    expect(focused?.matches(':disabled'), `${described(focused)} is disabled`).toBe(false);
  });
}
