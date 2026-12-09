/**
 * Asking before something that cannot be taken back, in the app's own dialog rather than the
 * browser's `confirm()`, which cannot be styled, blocks the page and reads poorly to screen readers.
 */
import type { ReactElement, ReactNode } from 'react';
import type { ApiError } from '../api/client';
import { Modal } from './Modal';

export function ConfirmDialog({
  title,
  children,
  confirmLabel,
  busy,
  failure,
  onConfirm,
  onCancel,
  testId,
}: {
  title: string;
  /** what will happen, and what will not */
  children: ReactNode;
  confirmLabel: string;
  busy?: boolean;
  failure?: ApiError | null;
  onConfirm: () => void;
  onCancel: () => void;
  testId?: string;
}): ReactElement {
  return (
    <Modal
      title={title}
      onClose={onCancel}
      busy={busy}
      failure={failure}
      onSubmit={onConfirm}
      footer={
        <>
          {/* the safe choice has the focus, so Enter does not destroy anything by accident */}
          <button type="button" className="btn" onClick={onCancel} disabled={busy} data-autofocus>
            Cancel
          </button>
          <button type="submit" className="btn danger" disabled={busy} data-testid={testId}>
            {confirmLabel}
          </button>
        </>
      }
    >
      <p>{children}</p>
    </Modal>
  );
}
