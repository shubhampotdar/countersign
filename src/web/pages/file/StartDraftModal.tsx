/** Starting a draft of a file: a name for the work, then the draft's page. */
import { useState, type ReactElement } from 'react';
import { useNavigate } from 'react-router-dom';
import type { DraftRecord } from '../../../shared/api/records';
import { T } from '../../../shared/glossary';
import { request } from '../../api/client';
import { useAction } from '../../api/hooks';
import { Modal } from '../../components/Modal';

export function StartDraftModal({
  fileId,
  mainNumber,
  onClose,
}: {
  fileId: number;
  mainNumber: number;
  onClose: () => void;
}): ReactElement {
  const navigate = useNavigate();
  const { busy, failure, run } = useAction({ inDialog: true });
  const [name, setName] = useState('');
  const start = (): Promise<boolean> =>
    run(async () => {
      const draft = await request<DraftRecord>(`/files/${fileId}/drafts`, { body: { name } });
      navigate(`/d/${draft.id}`);
    });
  return (
    <Modal
      title={T.startDraft}
      onClose={onClose}
      busy={busy}
      failure={failure}
      onSubmit={() => void start()}
      footer={
        <>
          <button type="button" className="btn" onClick={onClose} disabled={busy}>
            Cancel
          </button>
          <button
            type="submit"
            className="btn primary"
            disabled={busy || !name.trim()}
            data-testid="create-draft"
          >
            Start draft
          </button>
        </>
      }
    >
      <label className="field">
        What are you working on?
        <input
          className="input"
          value={name}
          onChange={(e) => setName(e.target.value)}
          placeholder="e.g. 2027 opex budget"
          data-autofocus
          data-testid="draft-name"
        />
        <span className="hint">
          Your draft starts as a copy of {T.main} version {mainNumber}. {T.main} is not affected
          until your changes are approved and merged.
        </span>
      </label>
    </Modal>
  );
}
