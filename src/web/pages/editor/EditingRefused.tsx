/** The editor's place for someone who may not change this draft: the server's reason, and the way back. */
import type { ReactElement } from 'react';
import { ArrowLeft, Lock } from 'lucide-react';
import { Link } from 'react-router-dom';

export function EditingRefused({
  draftId,
  reason,
}: {
  draftId: number;
  reason: string;
}): ReactElement {
  return (
    <div className="page">
      <div className="banner warn" role="alert" data-testid="editor-refused">
        <Lock size={16} aria-hidden />
        <span className="grow">{reason}</span>
        <Link className="btn sm" to={`/d/${draftId}`}>
          <ArrowLeft size={13} aria-hidden /> Back to the draft
        </Link>
      </div>
    </div>
  );
}
