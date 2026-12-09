/** Submitting a review: approve, or request changes (which needs a note saying what). */
import { useState, type ReactElement } from 'react';
import { Check } from 'lucide-react';
import { T } from '../../../shared/glossary';
import { api, errorMessage } from '../../api';
import { Modal } from '../../components/ui';
import { useToast } from '../../toast';

export type ReviewState = 'approved' | 'changes_requested';

export function ReviewModal({
  crId,
  initial,
  onClose,
  onDone,
}: {
  crId: number;
  initial: ReviewState;
  onClose: () => void;
  onDone: () => void;
}): ReactElement {
  const toast = useToast();
  const [state, setState] = useState(initial);
  const [body, setBody] = useState('');
  const [busy, setBusy] = useState(false);
  const approving = state === 'approved';
  const submit = async (): Promise<void> => {
    setBusy(true);
    try {
      await api(`/change-requests/${crId}/reviews`, { body: { state, body } });
      toast('ok', approving ? 'Approved' : 'Changes requested');
      onDone();
    } catch (e) {
      toast('error', errorMessage(e));
      setBusy(false);
    }
  };
  return (
    <Modal
      title="Submit your review"
      onClose={onClose}
      footer={
        <>
          <button type="button" className="btn" onClick={onClose}>
            Cancel
          </button>
          <button
            type="button"
            className={`btn ${approving ? 'ok' : 'primary'}`}
            disabled={busy || (!approving && !body.trim())}
            onClick={submit}
            data-testid="submit-review"
          >
            {approving ? (
              <>
                <Check size={15} /> Approve
              </>
            ) : (
              'Request changes'
            )}
          </button>
        </>
      }
    >
      <div className="col" style={{ gap: 8 }}>
        <label className="toggle" style={{ fontSize: 14 }}>
          <input type="radio" checked={approving} onChange={() => setState('approved')} />{' '}
          <b>{T.approve}</b>{' '}
          <span className="muted">These changes can be merged into {T.main}.</span>
        </label>
        <label className="toggle" style={{ fontSize: 14 }}>
          <input type="radio" checked={!approving} onChange={() => setState('changes_requested')} />{' '}
          <b>{T.requestChanges}</b> <span className="muted">Blocks merging until addressed.</span>
        </label>
      </div>
      <textarea
        className="textarea"
        placeholder={approving ? 'Optional note' : 'What needs to change?'}
        aria-label="Review note"
        value={body}
        onChange={(e) => setBody(e.target.value)}
        data-testid="review-body"
      />
    </Modal>
  );
}
