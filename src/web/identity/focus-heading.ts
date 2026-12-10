/**
 * When the person using the app changes (signing in or out, or acting as someone else in the
 * demo), the whole page is swapped for another and the focus is lost. The new page's heading
 * takes it once it is drawn, so a screen reader starts reading there.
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

/** Focus the page's heading as soon as there is one; the returned function stops waiting. */
export function focusHeadingWhenDrawn(): () => void {
  if (focusHeading()) return () => undefined;
  const observer = new MutationObserver(() => {
    if (focusHeading()) stop();
  });
  const timer = setTimeout(stop, WAIT_MS);
  function stop(): void {
    observer.disconnect();
    clearTimeout(timer);
  }
  observer.observe(document.body, { childList: true, subtree: true });
  return stop;
}
