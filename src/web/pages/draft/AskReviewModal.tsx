/** Opening a change request for a draft: a title, why, and who should review it. */
import { useState, type ReactElement } from 'react';
import { useNavigate } from 'react-router-dom';
import { GitPullRequest } from 'lucide-react';
import type { FileKind } from '../../../engine/browser';
import type { ChangeRequestRecord, DraftRecord, FileRecord } from '../../../shared/api/records';
import { T } from '../../../shared/glossary';
import { request } from '../../api/client';
import { useAction } from '../../api/hooks';
import { Modal } from '../../components/Modal';
import { Avatar } from '../../components/ui';
import { useSession } from '../../session';
import { useToast } from '../../toast';

/** Who the demo suggests as reviewer: General Counsel for documents, the VP for workbooks. */
const SUGGESTED_REVIEWER: Record<FileKind, string> = { docx: 'david', xlsx: 'elena' };

export function AskReviewModal({
  draft,
  file,
  onClose,
}: {
  draft: DraftRecord;
  file: FileRecord;
  onClose: () => void;
}): ReactElement {
  const { boot, userId } = useSession();
  const navigate = useNavigate();
  const toast = useToast();
  const [title, setTitle] = useState(draft.name);
  const [description, setDescription] = useState('');
  const others = (boot?.users ?? []).filter((u) => u.id !== userId);
  const [reviewers, setReviewers] = useState<string[]>(() =>
    others.filter((u) => u.id === SUGGESTED_REVIEWER[file.kind]).map((u) => u.id),
  );
  const toggleReviewer = (reviewerId: string, on: boolean): void =>
    setReviewers((current) =>
      on ? [...current, reviewerId] : current.filter((r) => r !== reviewerId),
    );
  const { busy, failure, run } = useAction({ inDialog: true });
  const submit = (): Promise<boolean> =>
    run(async () => {
      const cr = await request<ChangeRequestRecord>(`/drafts/${draft.id}/change-request`, {
        body: { title, description, reviewers },
      });
      toast('ok', `${T.changeRequest} #${cr.number} opened`);
      navigate(`/cr/${cr.id}`);
    });
  return (
    <Modal
      title={T.openChangeRequest}
      onClose={onClose}
      busy={busy}
      failure={failure}
      onSubmit={() => void submit()}
      width={600}
      footer={
        <>
          <button type="button" className="btn" onClick={onClose} disabled={busy}>
            Cancel
          </button>
          <button
            type="submit"
            className="btn primary"
            disabled={!title.trim() || busy}
            data-testid="open-cr"
          >
            <GitPullRequest size={15} /> Open {T.changeRequest.toLowerCase()}
          </button>
        </>
      }
    >
      <label className="field">
        Title
        <input
          className="input"
          value={title}
          onChange={(e) => setTitle(e.target.value)}
          data-autofocus
          data-testid="cr-title"
        />
      </label>
      <label className="field">
        Description{' '}
        <span className="hint">Why are you making this change? What should reviewers look at?</span>
        <textarea
          className="textarea"
          value={description}
          onChange={(e) => setDescription(e.target.value)}
          data-testid="cr-description"
        />
      </label>
      <fieldset className="plain">
        <legend>Reviewers</legend>
        <div className="col" style={{ gap: 6, marginTop: 4 }}>
          {others.map((u) => (
            <label key={u.id} className="toggle" style={{ fontSize: 13.5 }}>
              <input
                type="checkbox"
                checked={reviewers.includes(u.id)}
                onChange={(e) => toggleReviewer(u.id, e.target.checked)}
                data-testid={`reviewer-${u.id}`}
              />
              <Avatar user={u} size="sm" /> {u.name} <span className="muted">· {u.title}</span>
            </label>
          ))}
        </div>
      </fieldset>
      <div className="small muted">
        Checks run automatically when the request opens and on every new version.
      </div>
    </Modal>
  );
}
