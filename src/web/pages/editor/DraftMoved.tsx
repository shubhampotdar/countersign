/**
 * Saving edits names the draft version they were made on: the one shown when the editor opened.
 * When a newer version was saved in the meantime the server refuses (409) and saves nothing: the
 * edits stay on screen, the newer version is named by who saved it (the person themself, in this
 * window or another, or someone else), and the edits go on top of it only when the person says
 * so. A place the newer version changed too is never written over quietly: both values are shown,
 * and the person keeps theirs or takes the newer one before anything is put on it (BothChanged). Until then a save is still made on the version they were made on. What became of a save
 * whose answer was lost is said here too (save-attempt.ts), and never guessed.
 */
import { useState, type ReactElement } from 'react';
import { ArrowLeft, ExternalLink, RefreshCw } from 'lucide-react';
import { Link } from 'react-router-dom';
import type { DraftPageData } from '../../../shared/api/drafts';
import type { UsersById, VersionView } from '../../../shared/api/records';
import {
  CANNOT_TELL,
  cannotTell,
  MAY_BE_FORGOTTEN,
  mayBeForgotten,
  type ApiError,
} from '../../api/client';
import { wayOut, type ConflictPlan } from '../../api/conflicts';
import { useExpectedVersion } from '../../api/useExpectedVersion';
import { takeLostFocus } from '../../components/focus-landing';
import { Person } from '../../components/ui';
import { KnownPeople } from '../../people';
import type { SaveOutcome } from './save-attempt';
import { BothChangedChoice, type PutOnNewer } from './BothChangedChoice';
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
  /** a save was refused for it (rather than the page showing it on loading) */
  refused: boolean;
  /** the people read with the newer version, to name its author */
  people: UsersById;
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
  // before it) is offered the same way as one a refused save named. Newer only: once the edits are
  // put on a version the page has not loaded, the page's own head is the older one (ids only grow)
  const newer = learnt.newer ?? (draft.head.id > expected.id ? draft.head : null);
  const [stopped, setStopped] = useState<string | null>(null);
  return {
    headVersionId: expected.id,
    newer,
    refused: learnt.newer !== null,
    people: learnt.people,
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

/** What became of the last save, when it is not simply "saved". */
function OutcomeNotice({
  outcome,
  onCheckAgain,
  draftId,
}: {
  outcome: SaveOutcome;
  onCheckAgain: () => void;
  draftId: number;
}): ReactElement | null {
  if (outcome.state === 'checking') {
    return (
      <output className="banner info mb" data-testid="save-checking">
        Still saving: asking the server whether your last save went through…
      </output>
    );
  }
  if (outcome.state === 'not-made') {
    return (
      <div
        className="banner warn mb"
        role="alert"
        data-testid="save-not-made"
        tabIndex={-1}
        ref={takeLostFocus}
      >
        Your last save has not gone through so far. Your edits are still here: save again when you
        are ready, and they are saved only once.
      </div>
    );
  }
  if (outcome.state === 'out-of-reach') {
    // known, and nothing more to do here: no link, since the draft can no longer be opened
    return (
      <div
        className="banner info mb"
        role="alert"
        data-testid="save-out-of-reach"
        tabIndex={-1}
        ref={takeLostFocus}
      >
        {outcome.words}
      </div>
    );
  }
  if (outcome.state === 'unknown' && outcome.words === MAY_BE_FORGOTTEN) {
    // asking again would only say "none" again: where to look instead, in a new tab (edits stay)
    return (
      <div
        className="banner warn mb"
        role="alert"
        data-testid="save-unknown"
        tabIndex={-1}
        ref={takeLostFocus}
      >
        <div className="grow">
          {mayBeForgotten('last save', 'the draft’s versions')} Your edits are still here.
        </div>
        <a className="btn sm" href={`/d/${draftId}`} target="_blank" rel="noreferrer">
          <ExternalLink size={13} /> See the draft’s versions
        </a>
      </div>
    );
  }
  if (outcome.state === 'unknown') {
    return (
      <div
        className="banner warn mb"
        role="alert"
        data-testid="save-unknown"
        tabIndex={-1}
        ref={takeLostFocus}
      >
        <div className="grow">
          {outcome.words === CANNOT_TELL
            ? cannotTell('last save', 'Your edits are still here.')
            : outcome.words}
        </div>
        <button type="button" className="btn sm primary" onClick={onCheckAgain}>
          <RefreshCw size={13} /> Check again
        </button>
      </div>
    );
  }
  return null;
}

export function DraftMoved({
  draftId,
  head,
  me,
  outcome,
  onCheckAgain,
  putOn: put,
}: {
  draftId: number;
  head: Pick<DraftHead, 'newer' | 'putOnNewer' | 'stopped' | 'refused' | 'people'>;
  /** who is editing: a newer version of their own is said to be theirs */
  me: string;
  outcome: SaveOutcome;
  onCheckAgain: () => void;
  /** how the edits are compared with the newer version, and a place both changed given up */
  putOn: PutOnNewer;
}): ReactElement | null {
  const { newer, stopped } = head;
  // asked about places both changed: while that is open, putting the edits on waits for it
  const [asking, setAsking] = useState<number | null>(null);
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
  const notice = <OutcomeNotice outcome={outcome} onCheckAgain={onCheckAgain} draftId={draftId} />;
  // while the server is asked about the last save, its answer settles what to say
  if (!newer || outcome.state === 'checking') return notice;
  const mine = newer.authorId === me;
  // their own newer version, and their last save's outcome not known, or "nothing under its key"
  // (as the server also says of a key it has let go): it may hold these edits
  const compareFirst = mine && (outcome.state === 'unknown' || outcome.state === 'not-made');
  // "nothing was saved" is not said beside a version of theirs that may hold the save
  const said = compareFirst && outcome.state === 'not-made' ? null : notice;
  const see = (
    <a
      className={`btn sm${compareFirst ? ' primary' : ''}`}
      href={`/d/${draftId}`}
      target="_blank"
      rel="noreferrer"
      data-testid="see-newer"
    >
      <ExternalLink size={13} /> {compareFirst ? 'Compare' : 'See'} version {newer.number}
    </a>
  );
  const putOn = (
    <button
      type="button"
      className={`btn sm${compareFirst ? '' : ' primary'}`}
      aria-pressed={asking === newer.id || undefined}
      onClick={() => setAsking(newer.id)}
      data-testid="put-on-newer"
    >
      Put my edits on version {newer.number}
    </button>
  );
  return (
    <>
      {said}
      <div
        className="banner warn mb"
        role="alert"
        data-testid="draft-moved"
        tabIndex={-1}
        ref={takeLostFocus}
      >
        <div className="grow">
          {mine ? (
            <>
              You saved version {newer.number} of this draft, in this window or another
              {head.refused ? ', so this save was not made' : ''}.{' '}
              {compareFirst
                ? `It may already hold these edits: compare it with them before putting them on it.`
                : `Your edits here are still unsaved. Look at version ${newer.number} first; then, if these edits still belong, put them on it and save.`}
            </>
          ) : (
            <>
              <KnownPeople users={head.people}>
                <Person id={newer.authorId} withAvatar={false} />
              </KnownPeople>{' '}
              saved version {newer.number} of this draft while you were editing
              {head.refused ? ', so nothing was saved' : ''}. Your edits are still here. Look at
              version {newer.number} first; then, if your edits still belong, put them on it and
              save.
            </>
          )}
        </div>
        {/* the main action is the primary button: comparing first, when the version may hold these edits */}
        {see}
        {putOn}
      </div>
      {asking === newer.id ? (
        <BothChangedChoice
          key={newer.id}
          newer={newer}
          putOn={put}
          onPut={() => {
            setAsking(null);
            head.putOnNewer();
          }}
          onCancel={() => setAsking(null)}
        />
      ) : null}
    </>
  );
}
