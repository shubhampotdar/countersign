/**
 * Saving edits names the draft version they were made on: the one shown when the editor opened.
 * When someone else saved a version in the meantime the server refuses (409) and saves nothing:
 * the edits stay on screen, the newer version is named, and they go on top of it only when the
 * person says so. Until then a save is still made on the version they were made on.
 */
import { useState, type ReactElement } from 'react';
import { ArrowLeft, ExternalLink } from 'lucide-react';
import { Link } from 'react-router-dom';
import type { DraftPageData } from '../../../shared/api/drafts';
import type { VersionView } from '../../../shared/api/records';
import type { ApiError } from '../../api/client';
import { wayOut, type ConflictPlan } from '../../api/conflicts';
import { useExpectedVersion } from '../../api/useExpectedVersion';
import { takeLostFocus } from '../../components/focus-landing';
import { useNewerVersion } from '../draft/useNewerVersion';

/**
 * A newer version is named, and the edits can be put on it. Any other refusal (the draft closed
 * meanwhile, or one the editor does not expect) stops the editor: its save would only be refused
 * again, so the server's words are shown with the way back to the draft.
 */
const ON_CONFLICT: ConflictPlan<'newer' | 'stop'> = {
  head_moved: 'newer',
  main_moved: 'stop',
  request_not_open: 'stop',
  draft_not_active: 'stop',
  copy_expired: 'stop',
  merge_blocked: 'stop',
  unresolved_conflicts: 'stop',
  self_check_failed: 'stop',
  already_exists: 'stop',
  unchanged: 'stop',
  webhook_inactive: 'stop',
  changed_since_shown: 'stop',
  in_progress: 'stop',
  other: 'stop',
};

export interface DraftHead {
  /** the version the next save is made on */
  headVersionId: number;
  /** the version that arrived while the person was editing, once a save was refused for it */
  newer: VersionView | null;
  /** for useAction's `handled`: takes a 409 by learning the draft's newest version */
  moved: (error: ApiError) => boolean;
  /** the person chose to put their edits on the newer version */
  putOnNewer: () => void;
  /** why nothing more can be saved here, in the server's words; null while saving can go on */
  stopped: string | null;
}

/** `savingOn`: the version the edits are to be saved on, kept with them. */
export function useDraftHead(draft: DraftPageData, savingOn: number): DraftHead {
  const expected = useExpectedVersion(savingOn, true);
  const learnt = useNewerVersion(draft.draft.id);
  const { learn, clear } = learnt;
  // a newer version the draft already shows (the page loaded again, or the edits were kept from
  // before it) is offered the same way as one a refused save named
  const newer = learnt.newer ?? (draft.head.id === expected.id ? null : draft.head);
  const [stopped, setStopped] = useState<string | null>(null);
  return {
    headVersionId: expected.id,
    newer,
    stopped,
    moved: (error) => {
      const way = wayOut(ON_CONFLICT, error);
      if (way === 'newer') return learn(error);
      if (way === 'stop') setStopped(error.message);
      return way !== null;
    },
    putOnNewer: () => {
      if (!newer) return;
      expected.moveTo(newer.id);
      clear();
    },
  };
}

export function DraftMoved({
  draftId,
  head,
}: {
  draftId: number;
  head: Pick<DraftHead, 'newer' | 'putOnNewer' | 'stopped'>;
}): ReactElement | null {
  const { newer, stopped } = head;
  if (stopped) {
    return (
      <div
        className="banner warn mb"
        role="alert"
        data-testid="editor-stopped"
        tabIndex={-1}
        ref={takeLostFocus}
      >
        <div className="grow">{stopped} Nothing was saved.</div>
        <Link className="btn sm" to={`/d/${draftId}`}>
          <ArrowLeft size={13} /> Back to the draft
        </Link>
      </div>
    );
  }
  if (!newer) return null;
  return (
    <div
      className="banner warn mb"
      role="alert"
      data-testid="draft-moved"
      tabIndex={-1}
      ref={takeLostFocus}
    >
      <div className="grow">
        Someone saved version {newer.number} of this draft while you were editing, so nothing was
        saved. Your edits are still here. Look at version {newer.number} first; then, if your edits
        still belong, put them on it and save.
      </div>
      <a className="btn sm" href={`/d/${draftId}`} target="_blank" rel="noreferrer">
        <ExternalLink size={13} /> See version {newer.number}
      </a>
      <button type="button" className="btn sm primary" onClick={head.putOnNewer}>
        Put my edits on version {newer.number}
      </button>
    </div>
  );
}
