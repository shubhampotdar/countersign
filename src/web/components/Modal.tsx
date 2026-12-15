/**
 * A modal dialog on the native `<dialog>`, opened with showModal(): the browser keeps focus inside
 * it, makes the page behind inert, and closes it with Escape. Focus starts on the element marked
 * `data-autofocus`, or on the first control, and returns to where it was when the dialog closes.
 * With `onSubmit`, the body and footer are one form: Enter in a field, or a footer button of type
 * "submit", submits it. While `busy` (its action is in flight) it cannot be closed, so what was
 * asked for never finishes behind a closed dialog. A dialog that is not `dismissible` has no
 * close button and ignores Escape and the backdrop: only its own buttons leave it. A `failure`
 * shows inside it, above the footer: a toast would sit under the backdrop, out of reach.
 */
import { useEffect, useId, useRef, type ReactElement, type ReactNode } from 'react';
import { X } from 'lucide-react';
import type { ApiError } from '../api/client';
import { ErrorState } from './states';
import { takeFocusLeftLost } from './focus-landing';
import { BusyButton } from './BusyButton';

export function Modal({
  title,
  onClose,
  children,
  footer,
  width,
  onSubmit,
  busy = false,
  dismissible = true,
  failure = null,
}: {
  title: ReactNode;
  onClose: () => void;
  children: ReactNode;
  footer?: ReactNode;
  width?: number;
  /** called with the dialog's form, so a mistake can be found inside it */
  onSubmit?: (form: HTMLFormElement) => void;
  busy?: boolean;
  dismissible?: boolean;
  failure?: ApiError | null;
}): ReactElement {
  const ref = useRef<HTMLDialogElement>(null);
  const titleId = useId();
  /** set while the dialog goes away with its owner, the one time the browser may close it */
  const leaving = useRef(false);
  useEffect(() => {
    const dialog = ref.current;
    if (!dialog) return;
    leaving.current = false;
    const returnFocusTo = document.activeElement;
    dialog.showModal();
    dialog.querySelector<HTMLElement>('[data-autofocus]')?.focus();
    return () => {
      leaving.current = true;
      dialog.close();
      if (returnFocusTo instanceof HTMLElement) returnFocusTo.focus();
    };
  }, []);
  const locked = busy || !dismissible;
  const close = (): void => {
    if (!locked) onClose();
  };
  const content = (
    <>
      <div className="modal-b">
        {children}
        {failure ? (
          // a refusal that disabled or removed the button that sent it: focus lands on its words, unless
          // a way on offered with them took it
          <div
            key={failure.requestId ?? failure.message}
            tabIndex={-1}
            ref={takeFocusLeftLost}
            data-testid="dialog-failure"
          >
            <ErrorState error={failure} />
          </div>
        ) : null}
      </div>
      {footer ? <div className="modal-f">{footer}</div> : null}
    </>
  );
  return (
    // a click on the backdrop lands on the dialog itself, whose content fills it edge to edge;
    // keyboard users close it with Escape or the Close button
    // oxlint-disable-next-line jsx-a11y/click-events-have-key-events, jsx-a11y/no-noninteractive-element-interactions
    <dialog
      ref={ref}
      className="modal"
      style={width ? { width } : undefined}
      aria-labelledby={titleId}
      onCancel={(e) => {
        // Escape: let the owner decide, so its state and the dialog never disagree
        e.preventDefault();
        close();
      }}
      onKeyDown={(e) => {
        // a browser lets a second Escape close a dialog whatever cancel said; not this one now
        if (e.key === 'Escape' && locked) e.preventDefault();
      }}
      onClose={(e) => {
        // closed by the browser after all: open it again, since its owner still shows it
        if (!leaving.current) e.currentTarget.showModal();
      }}
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) close();
      }}
    >
      <div className="modal-h">
        <h2 className="grow" id={titleId}>
          {title}
        </h2>
        {dismissible ? (
          <BusyButton
            type="button"
            className="btn ghost sm"
            onClick={close}
            busy={busy}
            aria-label="Close"
          >
            <X size={16} />
          </BusyButton>
        ) : null}
      </div>
      {onSubmit ? (
        <form
          className="modal-form"
          // a dialog's form is checked by its owner; the browser's own bubbles would come first
          noValidate
          onSubmit={(e) => {
            e.preventDefault();
            onSubmit(e.currentTarget);
          }}
        >
          {content}
        </form>
      ) : (
        content
      )}
    </dialog>
  );
}
