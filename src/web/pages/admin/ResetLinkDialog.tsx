/**
 * Making a password reset link for someone, to pass on. Making it signs them out everywhere and
 * revokes their API tokens at once, since whoever needs the link may be taking the account back;
 * the dialog says so before it is made.
 */
import { useState, type ReactElement } from 'react';
import { createPasswordResetLink, type AdminUser } from '../../../shared/api/admin';
import { call } from '../../api/call';
import { useAction } from '../../api/hooks';
import { Modal } from '../../components/Modal';
import { OneTimeSecret } from '../../components/OneTimeSecret';
import { Time } from '../../components/ui';
import { BusyButton } from '../../components/BusyButton';

export function ResetLinkDialog({
  user,
  onClose,
}: {
  user: AdminUser;
  onClose: () => void;
}): ReactElement {
  const { busy, failed, failure, run } = useAction({ inDialog: true });
  const [made, setMade] = useState<{ link: string; expiresAt: string } | null>(null);
  const make = (): Promise<boolean> =>
    run(async () => {
      setMade(await call(createPasswordResetLink, { params: { userId: user.id } }));
    });
  return (
    <Modal
      title={`Password reset link for ${user.name}`}
      onClose={onClose}
      busy={busy}
      failure={failure}
      footer={
        made ? (
          <button type="button" className="btn primary" onClick={onClose}>
            Done
          </button>
        ) : (
          <>
            <BusyButton type="button" className="btn" onClick={onClose} busy={busy} quiet>
              Cancel
            </BusyButton>
            <BusyButton
              type="button"
              className="btn primary"
              onClick={() => void make()}
              busy={busy}
              failed={failed}
            >
              {busy ? 'Making…' : 'Make link'}
            </BusyButton>
          </>
        )
      }
    >
      {made ? (
        <>
          <OneTimeSecret
            label="Password reset link"
            value={made.link}
            note={`Pass this on to ${user.name}: it is shown only now and works once.`}
          />
          <div className="small muted">
            It expires <Time iso={made.expiresAt} />.
          </div>
        </>
      ) : (
        <p>
          Making the link signs {user.name} out of every browser and revokes their API tokens now,
          in case someone else has their account. They set a new password with the link.
        </p>
      )}
    </Modal>
  );
}
