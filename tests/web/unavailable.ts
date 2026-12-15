/**
 * Whether a control cannot be used now: disabled for a reason that is not work (nothing typed
 * yet), or aria-disabled while it works (BusyButton keeps a busy control focusable, so it is not
 * `disabled`).
 */
export function unavailable(control: Element): boolean {
  return (
    (control instanceof HTMLButtonElement && control.disabled) ||
    control.getAttribute('aria-disabled') === 'true'
  );
}
