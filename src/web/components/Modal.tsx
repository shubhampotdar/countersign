/**
 * A modal dialog on the native `<dialog>`, opened with showModal(): the browser keeps focus inside
 * it, makes the page behind inert, and closes it with Escape. Focus starts on the element marked
 * `data-autofocus`, or on the first control, and returns to where it was when the dialog closes.
 * With `onSubmit`, the body and footer are one form: Enter in a field, or a footer button of type
 * "submit", submits it.
 */
import { useEffect, useId, useRef, type ReactElement, type ReactNode } from 'react';
import { X } from 'lucide-react';

export function Modal({
  title,
  onClose,
  children,
  footer,
  width,
  onSubmit,
}: {
  title: ReactNode;
  onClose: () => void;
  children: ReactNode;
  footer?: ReactNode;
  width?: number;
  onSubmit?: () => void;
}): ReactElement {
  const ref = useRef<HTMLDialogElement>(null);
  const titleId = useId();
  useEffect(() => {
    const dialog = ref.current;
    if (!dialog) return;
    const returnFocusTo = document.activeElement;
    dialog.showModal();
    dialog.querySelector<HTMLElement>('[data-autofocus]')?.focus();
    return () => {
      dialog.close();
      if (returnFocusTo instanceof HTMLElement) returnFocusTo.focus();
    };
  }, []);
  const content = (
    <>
      <div className="modal-b">{children}</div>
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
        onClose();
      }}
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="modal-h">
        <h2 className="grow" id={titleId}>
          {title}
        </h2>
        <button type="button" className="btn ghost sm" onClick={onClose} aria-label="Close">
          <X size={16} />
        </button>
      </div>
      {onSubmit ? (
        <form
          className="modal-form"
          onSubmit={(e) => {
            e.preventDefault();
            onSubmit();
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
