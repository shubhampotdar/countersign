/** Whether a key press is typing into a field, which a page-wide shortcut must leave alone. */
export function isTyping(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  return (
    target.tagName === 'INPUT' ||
    target.tagName === 'TEXTAREA' ||
    target.tagName === 'SELECT' ||
    target.isContentEditable
  );
}

/**
 * Cmd, Ctrl or Alt is held: the key is the browser's or the system's (print, find, back), so the
 * page's own single-key shortcuts leave it alone.
 */
export function heldModifier(e: { metaKey: boolean; ctrlKey: boolean; altKey: boolean }): boolean {
  return e.metaKey || e.ctrlKey || e.altKey;
}
