/**
 * Asking before something that cannot be taken back, in the app's own dialog rather than the
 * browser's `confirm()`, which cannot be styled, blocks the page and reads poorly to screen readers.
 */
import type { ReactElement, ReactNode } from 'react';
import type { ApiError } from '../api/client';
import { Modal } from './Modal';
import { BusyButton } from './BusyButton';

export function ConfirmDialog({
  title,
  children,
  confirmLabel,
  busy,
  failed,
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
  /** how the last confirmation ended, from the hook that ran it */
  failed?: boolean;
  failure?: ApiError | null;
  onConfirm: () => void;
  onCancel: () => void;
  testId?: string;
}): ReactElement {
  return (
    <Modal
      title={title}
      onClose={onCancel}
      busy={busy === true}
      failure={failure}
      onSubmit={onConfirm}
      footer={
        <>
          {/* the safe choice has the focus, so Enter does not destroy anything by accident */}
          <BusyButton
            type="button"
            className="btn"
            onClick={onCancel}
            busy={busy === true}
            data-autofocus
            quiet
          >
            Cancel
          </BusyButton>
          <BusyButton
            type="submit"
            className="btn danger"
            busy={busy === true}
            failed={failed}
            data-testid={testId}
          >
            {confirmLabel}
          </BusyButton>
        </>
      }
    >
      <p>{children}</p>
    </Modal>
  );
}
