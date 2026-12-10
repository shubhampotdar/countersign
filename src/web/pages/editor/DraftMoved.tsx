/**
 * Saving edits names the draft version they were made on. When someone else saved a version in
 * the meantime the server refuses (409) and saves nothing: the edits stay on screen, the newer
 * version is named, and the next save applies them on top of it.
 */
import { useState, type ReactElement } from 'react';
import { ExternalLink } from 'lucide-react';
import { getDraft, type DraftPageData } from '../../../shared/api/drafts';
import type { VersionView } from '../../../shared/api/records';
import type { ApiError } from '../../api/client';
import { call } from '../../api/call';
import { useToast } from '../../toast';

export interface DraftHead {
  /** the version the next save is made on */
  headVersionId: number;
  /** the version that arrived while the person was editing, once a save was refused for it */
  newer: VersionView | null;
  /** for useAction's `handled`: takes a 409 by learning the draft's newest version */
  moved: (error: ApiError) => boolean;
}

export function useDraftHead(draft: DraftPageData): DraftHead {
  const toast = useToast();
  const [newer, setNewer] = useState<VersionView | null>(null);
  const moved = (error: ApiError): boolean => {
    if (error.status !== 409) return false;
    const before = newer?.id ?? draft.head.id;
    // a 409 also comes for a draft that closed meanwhile: only a newer version is named as one
    void call(getDraft, { params: { id: draft.draft.id } })
      .then((fresh) => {
        if (fresh.head.id === before) toast('error', error.message);
        else setNewer(fresh.head);
      })
      .catch(() => toast('error', error.message));
    return true;
  };
  return { headVersionId: newer?.id ?? draft.head.id, newer, moved };
}

export function DraftMoved({
  draftId,
  newer,
}: {
  draftId: number;
  newer: VersionView | null;
}): ReactElement | null {
  if (!newer) return null;
  return (
    <div className="banner warn mb" role="alert" data-testid="draft-moved">
      <div className="grow">
        Someone saved version {newer.number} of this draft while you were editing, so nothing was
        saved. Your edits are still here: save again to apply them on top of version {newer.number}.
      </div>
      <a className="btn sm" href={`/d/${draftId}`} target="_blank" rel="noreferrer">
        <ExternalLink size={13} /> See version {newer.number}
      </a>
    </div>
  );
}
