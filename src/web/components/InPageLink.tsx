/**
 * A link to a place on the same page. The browser would scroll to it but leave the focus where
 * the link was (in a sticky footer, say), so a keyboard or screen reader would carry on from
 * there: this moves the focus to the place too. The place takes the focus (tabIndex -1) and keeps
 * clear of the sticky top bar (layout.css).
 */
import type { ReactElement, ReactNode } from 'react';

export function InPageLink({ to, children }: { to: string; children: ReactNode }): ReactElement {
  return (
    <a
      href={`#${to}`}
      onClick={(event) => {
        const target = document.getElementById(to);
        if (!target) return;
        event.preventDefault();
        target.scrollIntoView({ block: 'start' });
        target.focus({ preventScroll: true });
      }}
    >
      {children}
    </a>
  );
}
