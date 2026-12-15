/**
 * A button that works without letting go of the focus. Disabling a focused control to show work
 * drops the focus to the page, so a keyboard or screen reader user loses their place: while busy
 * this button stays focusable, says so (aria-busy, aria-disabled), ignores further presses, and its
 * label says what is happening. The start and the end are announced in a live region beside it.
 * `disabled` stays for reasons that are not work (nothing typed yet): those do not change while the
 * person presses it.
 */
import {
  useEffect,
  useState,
  type ButtonHTMLAttributes,
  type MouseEvent,
  type Ref,
  type ReactElement,
} from 'react';

/** How long "Finished." stays in the live region: long enough to be read out, then gone. */
const FINISHED_MS = 4000;

type Props = Omit<ButtonHTMLAttributes<HTMLButtonElement>, 'type'> & {
  busy: boolean;
  /** what the button says while it works ("Downloading…"); its own content when absent */
  busyLabel?: string;
  /**
   * held by what the press itself led to (the outcome of the last save cannot be told): presses
   * are ignored and it says it is unavailable, but it keeps the focus it had when pressed
   */
  held?: boolean;
  /** for a page that moves the focus to it (the document editor's Ctrl+S) */
  ref?: Ref<HTMLButtonElement>;
  /** a form's submit button: Enter in a field presses it, and a press while busy is ignored */
  type?: 'button' | 'submit';
};

export function BusyButton({
  busy,
  busyLabel,
  held = false,
  children,
  onClick,
  type = 'button',
  ...rest
}: Props): ReactElement {
  // "Finished." once the work ends, for a moment: worked out as busy changes, not after drawing
  const [wasBusy, setWasBusy] = useState(busy);
  const [finished, setFinished] = useState(false);
  if (busy !== wasBusy) {
    setWasBusy(busy);
    setFinished(!busy);
  }
  useEffect(() => {
    if (!finished) return undefined;
    const timer = setTimeout(() => setFinished(false), FINISHED_MS);
    return () => clearTimeout(timer);
  }, [finished]);
  const said = busy ? (busyLabel ?? 'Working…') : finished ? 'Finished.' : '';
  const shared = {
    ...rest,
    'aria-busy': busy || undefined,
    'aria-disabled': busy || held || rest.disabled || undefined,
    onClick: (event: MouseEvent<HTMLButtonElement>) => {
      if (busy || held) {
        event.preventDefault();
        return;
      }
      onClick?.(event);
    },
    children: busy && busyLabel ? busyLabel : children,
  };
  return (
    <>
      {type === 'submit' ? (
        <button type="submit" {...shared} />
      ) : (
        <button type="button" {...shared} />
      )}
      <output className="sr-only">{said}</output>
    </>
  );
}
