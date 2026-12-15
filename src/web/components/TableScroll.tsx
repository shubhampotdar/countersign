/**
 * A table that may be wider than a phone's screen: it scrolls sideways inside this box instead of
 * pushing the page wider. While it does, the box is a named region the keyboard can reach and
 * scroll with the arrow keys; when the table fits, it is not a stop on the way. In print the box
 * lies flat, so nothing on paper is hidden behind a scroll.
 */
import { useEffect, useRef, useState, type ReactElement, type ReactNode } from 'react';

export function TableScroll({
  label,
  children,
}: {
  /** what the table is, said when the box is reached ("Reviews") */
  label: string;
  children: ReactNode;
}): ReactElement {
  const box = useRef<HTMLDivElement>(null);
  const [scrolls, setScrolls] = useState(false);
  useEffect(() => {
    const element = box.current;
    if (!element || typeof ResizeObserver === 'undefined') return undefined;
    const measure = (): void => setScrolls(element.scrollWidth > element.clientWidth + 1);
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(element);
    return () => observer.disconnect();
  }, []);
  return (
    <div
      ref={box}
      className="table-scroll"
      {...(scrolls ? { role: 'region', 'aria-label': label, tabIndex: 0 } : {})}
    >
      {children}
    </div>
  );
}
