/**
 * The same draft edited in two tabs of one browser: each tab keeps only its own edits, and the
 * last to change something is what a reload or a closed tab finds, so the other tab's edits would
 * be lost without a word. When the other tab writes different edits, this one says so.
 */
import { useEffect, useState, type ReactElement } from 'react';
import { KEPT, onKeptElsewhere } from '../../kept';

export function EditedInAnotherTab({ draftId }: { draftId: number }): ReactElement | null {
  const [elsewhere, setElsewhere] = useState(false);
  useEffect(() => onKeptElsewhere(KEPT.editor(draftId), () => setElsewhere(true)), [draftId]);
  if (!elsewhere) return null;
  return (
    <div className="banner warn mb" role="alert" data-testid="edited-elsewhere">
      <div className="grow">
        This draft is being edited in another tab too. Each tab keeps only its own edits, and
        whichever tab changed something last is what a reload finds. Save the edits in one tab, then
        close the other, so none are lost.
      </div>
    </div>
  );
}
