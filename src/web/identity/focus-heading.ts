/**
 * When the person using the app changes (signing in or out, or acting as someone else in the
 * demo), the whole page is swapped for another and the focus is lost. The new page's heading
 * takes it once it is drawn, so a screen reader starts reading there. The same goes for any move to
 * another page that left focus nowhere (a save that takes the editor away), but there only while
 * focus is still lost: focus the person has moved since is never taken.
 */

/** Pages load their code and data first, so the heading may take a while to appear. */
const WAIT_MS = 10_000;

function focusHeading(): boolean {
  const heading = document.querySelector<HTMLElement>('h1');
  if (!heading) return false;
  // focusable from script only, not a stop for Tab
  if (!heading.hasAttribute('tabindex')) heading.tabIndex = -1;
  heading.focus({ preventScroll: true });
  return true;
}

/** Focus is on nothing in particular: the page itself. */
function focusLost(): boolean {
  return document.activeElement === null || document.activeElement === document.body;
}

/**
 * Focus the page's heading as soon as there is one; the returned function stops waiting.
 * `onlyIfLost`: give up as soon as focus is somewhere, rather than take it.
 */
export function focusHeadingWhenDrawn({ onlyIfLost = false } = {}): () => void {
  // true: done, by focusing the heading or because focus is the person's again
  const attempt = (): boolean => (onlyIfLost && !focusLost()) || focusHeading();
  if (attempt()) return () => undefined;
  const observer = new MutationObserver(() => {
    if (attempt()) stop();
  });
  const timer = setTimeout(stop, WAIT_MS);
  function stop(): void {
    observer.disconnect();
    clearTimeout(timer);
  }
  observer.observe(document.body, { childList: true, subtree: true });
  return stop;
}
