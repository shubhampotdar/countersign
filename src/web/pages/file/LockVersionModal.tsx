/** Naming and locking a version of Main, so "what changed since" can be asked of it later. */
import { useState, type ReactElement } from 'react';
import { Lock } from 'lucide-react';
import type { VersionView } from '../../../shared/api/records';
import { lockVersion } from '../../../shared/api/versions';
import { call } from '../../api/call';
import { useAction } from '../../api/hooks';
import { Modal } from '../../components/Modal';
import { useToast } from '../../toast';
import { BusyButton } from '../../components/BusyButton';

export function LockVersionModal({
  version,
  onClose,
  onDone,
}: {
  version: VersionView;
  onClose: () => void;
  onDone: () => void;
}): ReactElement {
  const toast = useToast();
  const { busy, failed, failure, run } = useAction({ inDialog: true });
  const [name, setName] = useState('');
  const save = (): Promise<boolean> =>
    run(async () => {
      await call(lockVersion, { params: { id: version.id }, body: { name } });
      toast('ok', `Version ${version.number} locked as “${name}”`);
      onDone();
    });
  return (
    <Modal
      title={`Name and lock version ${version.number}`}
      onClose={onClose}
      busy={busy}
      failure={failure}
      onSubmit={() => void save()}
      footer={
        <>
          <BusyButton type="button" className="btn" onClick={onClose} busy={busy} failed={failed}>
            Cancel
          </BusyButton>
          <BusyButton
            type="submit"
            className="btn primary"
            busy={busy}
            failed={failed}
            disabled={!name.trim()}
            data-testid="lock-save"
          >
            <Lock size={14} /> Lock
          </BusyButton>
        </>
      }
    >
      <label className="field">
        Name
        <input
          className="input"
          value={name}
          onChange={(e) => setName(e.target.value)}
          placeholder="e.g. IC version, Sent to lender 12 Nov, Execution version"
          data-autofocus
          data-testid="lock-name"
        />
        <span className="hint">
          A locked version keeps this name for good and appears at the top of the file page, one
          click away from “what changed since”.
        </span>
      </label>
    </Modal>
  );
}
