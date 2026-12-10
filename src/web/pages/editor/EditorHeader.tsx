/** The head of both in-browser editors: the way back to the draft, a note for the change, and saving. */
import type { ReactElement, ReactNode } from 'react';
import { Link } from 'react-router-dom';
import { ArrowLeft } from 'lucide-react';
import type { DraftPageData } from '../../../shared/api/drafts';
import { NotKeptNote } from '../../components/NotKeptNote';

export function EditorHeader({
  draft,
  detail,
  message,
  onMessage,
  messageTestId,
  children,
}: {
  draft: DraftPageData;
  /** what is being edited, after the draft's name, from its "·" on */
  detail: ReactNode;
  message: string;
  onMessage: (message: string) => void;
  messageTestId?: string;
  /** the editor's own buttons */
  children: ReactNode;
}): ReactElement {
  return (
    <div className="ph" style={{ marginBottom: 12 }}>
      <div className="grow">
        <h1>Edit in browser</h1>
        <div className="sub">
          <Link to={`/d/${draft.draft.id}`}>
            <ArrowLeft size={13} /> {draft.draft.name}
          </Link>{' '}
          {detail}
        </div>
        <NotKeptNote />
      </div>
      <div className="actions" style={{ alignItems: 'center' }}>
        <input
          className="input"
          style={{ width: 320 }}
          placeholder="Describe your change (optional)"
          aria-label="Describe your change"
          value={message}
          onChange={(e) => onMessage(e.target.value)}
          data-testid={messageTestId}
        />
        {children}
      </div>
    </div>
  );
}
