/**
 * Putting edits on a newer version of the draft ("version N") is a three-way merge, the server's:
 * the version the edits were made on is the base, version N one side and the edits the other, so
 * rows and paragraphs pair as a change request's merge pairs them, never by address (an inserted
 * row above no longer lands an edit on the wrong row). Each conflict is shown with the merge's own
 * card, its values from both sides, and decided as a merge's are. The edits are put on version N
 * and saved together, as its next version: the editor then shows the merged file itself.
 */
import { useEffect, useRef, useState, type ReactElement } from 'react';
import { AlertTriangle, RefreshCw } from 'lucide-react';
import { decisionsToken } from '../../../shared/api/change-requests';
import { getRebaseConflict, previewRebase, type RebasePreview } from '../../../shared/api/drafts';
import type { CellEdit, ParagraphEdit } from '../../../shared/api/drafts';
import type { VersionView } from '../../../shared/api/records';
import { call } from '../../api/call';
import { conflictReason, isCancelled, toApiError, type ApiError } from '../../api/client';
import { BusyButton } from '../../components/BusyButton';
import { takeLostFocus } from '../../components/focus-landing';
import { CUSTOM_CHOICE_PREFIX, plural } from '../../format';
import { ConflictCard, type SideNames } from '../merge/ConflictCard';
import { ConflictPager } from '../merge/ConflictPager';
import { PREVIEW_PAUSE_MS } from '../merge/useMergePreview';
import type { Resolutions } from '../merge/decisions';
import { versionName, versionNameInText } from '../../version-names';
import { asRebaseShown } from './rebase-words';
import { useWholeClashes } from './useWholeClashes';

/** The edits as the server takes them: a workbook's cells and rows, or a document's paragraphs. */
export interface EditsToPut {
  edits: CellEdit[];
  blocks: ParagraphEdit[];
}

/** A save of the edits put on a newer version, with the decisions on its clashes. */
export interface Onto {
  newer: VersionView;
  resolutions: Resolutions;
  /** takes a refusal this choice answers itself (a clash undecided, the merged file failing its check) */
  refused: (error: ApiError) => boolean;
}

/** What the editor gives for putting its edits on a newer version. */
export interface PutOnNewer {
  /** the version the edits were made on: the merge's base */
  editedOn: VersionView;
  /** the edits now, as the server takes them */
  edits: () => EditsToPut;
  /** saves the edits on the newer version with these decisions, as the draft's next version */
  save: (onto: Onto) => Promise<boolean>;
}

/**
 * What the preview is asked for: the decisions and the page. A new object each time it is to be
 * asked, so Try again (and a save refused) asks again with the same decisions. `now`: asked at
 * once (the first, Try again, another page); a change of decisions waits for typing to pause.
 */
interface Asked {
  readonly resolutions: Resolutions;
  readonly from: number;
  readonly now: boolean;
}

/** What each side is called here: the version the edits were made on, version N, and the edits. */
export function rebaseSides(editedOn: VersionView, newer: VersionView): SideNames {
  return {
    // a draft's versions are numbered apart from Main's: each says whose it is
    base: `${versionName(editedOn)} (you started from)`,
    main: `${versionName(newer)} (now)`,
    branch: 'Your edits',
  };
}

/** Refusals of the save this choice answers by showing the server's words and asking again. */
const ASKED_AGAIN = new Set(['unresolved_conflicts', 'self_check_failed', 'changed_since_shown']);

export function PutOnNewerChoice({
  draftId,
  newer,
  putOn,
  onCancel,
}: {
  draftId: number;
  newer: VersionView;
  putOn: PutOnNewer;
  onCancel: () => void;
}): ReactElement {
  const [asked, setAsked] = useState<Asked>({ resolutions: {}, from: 0, now: true });
  const { resolutions } = asked;
  const [customText, setCustomText] = useState<Readonly<Record<string, string>>>({});
  // the last preview had, kept through a failed ask so the clashes and their boxes stay
  const [preview, setPreview] = useState<RebasePreview | null>(null);
  const [failed, setFailed] = useState<string | null>(null);
  const askAgain = (): void => setAsked((was) => ({ ...was, now: true }));
  const setResolutions = (change: (was: Resolutions) => Resolutions): void =>
    setAsked((was) => ({ ...was, resolutions: change(was.resolutions), now: false }));
  const [refusal, setRefusal] = useState<string | null>(null);
  const [saving, setSaving] = useState(false);
  // the editor's edits are read when asked, the newest each time; the preview is asked again when
  // the decisions or the page change (or on Try again), not on every draw
  const edits = useRef(putOn.edits);
  useEffect(() => {
    edits.current = putOn.edits;
  });
  const editedOn = putOn.editedOn.id;
  // a clash cut short is fetched whole by the same rebase, with the decisions held now
  const wholes = useWholeClashes(
    (conflictId) =>
      call(getRebaseConflict, {
        params: { id: draftId },
        body: { editedOn, onto: newer.id, ...edits.current(), resolutions, conflictId },
      }).then((answer) => answer.conflict),
    askAgain,
  );
  // a newer ask cancels the one in flight, so an older answer never stands for newer decisions;
  // the server allows each person a few previews a minute, so typing asks once it pauses
  useEffect(() => {
    const controller = new AbortController();
    const ask = (): void => {
      call(previewRebase, {
        params: { id: draftId },
        body: {
          editedOn,
          onto: newer.id,
          ...edits.current(),
          resolutions: asked.resolutions,
          conflictsFrom: asked.from,
        },
        onlyAsks: true,
        signal: controller.signal,
      }).then(
        (next) => {
          setPreview(next);
          setFailed(null);
        },
        (error: unknown) => {
          if (!isCancelled(error)) setFailed(toApiError(error).message);
        },
      );
    };
    if (asked.now) {
      ask();
      return () => controller.abort();
    }
    const timer = setTimeout(ask, PREVIEW_PAUSE_MS);
    return () => {
      clearTimeout(timer);
      controller.abort();
    };
  }, [draftId, editedOn, newer.id, asked]);

  if (!preview && !failed) {
    return (
      <output className="banner info mb" data-testid="put-on-newer-reading">
        Putting your edits on {versionNameInText(newer)} to see what clashes…
      </output>
    );
  }
  if (!preview) {
    return (
      <div className="banner warn mb" role="alert" tabIndex={-1} ref={takeLostFocus}>
        <div className="grow">
          Your edits could not be put on {versionNameInText(newer)} to compare them, so nothing was
          saved. {failed}
        </div>
        <button
          type="button"
          className="btn sm"
          onClick={() => {
            setFailed(null);
            askAgain();
          }}
        >
          <RefreshCw size={13} /> Try again
        </button>
      </div>
    );
  }
  // a preview for other decisions than those held now says nothing about them, and one that
  // failed says nothing at all: Save waits for a preview of exactly what is chosen and typed
  const current = !failed && preview.decisions === decisionsToken(resolutions);
  const ready = current && preview.clean;
  const sides = rebaseSides(putOn.editedOn, newer);
  const choose = (id: string, choice: string): void => {
    setRefusal(null);
    setResolutions((was) => ({ ...was, [id]: choice }));
  };
  const typeCustom = (id: string, text: string): void => {
    setCustomText((was) => ({ ...was, [id]: text }));
    if (text) choose(id, `${CUSTOM_CHOICE_PREFIX}${text}`);
    else setResolutions(({ [id]: _typed, ...rest }) => rest);
  };
  const save = (): void => {
    if (!ready || saving) return;
    setSaving(true);
    void putOn
      .save({
        newer,
        resolutions,
        refused: (error) => {
          const code = conflictReason(error);
          if (!code || !ASKED_AGAIN.has(code)) return false;
          setRefusal(error.message);
          askAgain();
          return true;
        },
      })
      .finally(() => setSaving(false));
  };
  const count = preview.conflictCount;
  const paged = count > preview.conflicts.length;
  return (
    <section
      className="card mb"
      data-testid="put-on-newer-choice"
      aria-labelledby="put-on-newer-title"
      tabIndex={-1}
      ref={takeLostFocus}
    >
      <div className="card-h">
        {count > 0 ? <AlertTriangle size={15} color="var(--warn-solid)" /> : null}
        <b id="put-on-newer-title">
          {count > 0
            ? `Your edits and ${versionNameInText(newer)} clash in ${plural(count, 'place')}`
            : `Your edits go on ${versionNameInText(newer)} with nothing to choose`}
        </b>
      </div>
      <div className="card-b col" style={{ gap: 12 }}>
        <div className="small">
          {count > 0
            ? `Each is shown with what ${versionNameInText(putOn.editedOn)} held, what ${versionNameInText(newer)} holds and what you made it. Choose what each should hold: nothing is saved until every one is chosen.`
            : `Rows and paragraphs ${versionNameInText(newer)} added or moved are matched up first, so each edit lands where it belongs.`}
        </div>
        {preview.notices.length ? (
          <ul className="small muted" data-testid="put-on-newer-notices">
            {preview.notices.map((notice) => (
              <li key={notice}>{notice}</li>
            ))}
          </ul>
        ) : null}
        {paged ? (
          <ConflictPager
            from={preview.conflictsFrom}
            shown={preview.conflicts.length}
            total={count}
            turningTo={null}
            onTurn={(from) => setAsked((was) => ({ ...was, from, now: true }))}
            place="top"
          />
        ) : null}
        {preview.conflicts.map((conflict, index) => (
          <ConflictCard
            key={conflict.id}
            // the engine's "Main" and "the draft", said as version N and your edits
            conflict={asRebaseShown(conflict, versionNameInText(newer))}
            whole={((whole) => whole && asRebaseShown(whole, versionNameInText(newer)))(
              wholes.wholeOf(conflict),
            )}
            wholeAsk={wholes.askOf(conflict)}
            onShowWhole={() => wholes.showWhole(conflict)}
            sideNames={sides}
            number={preview.conflictsFrom + index + 1}
            choice={resolutions[conflict.id]}
            customText={customText[conflict.id] ?? ''}
            onChoose={(choice) => choose(conflict.id, choice)}
            onCustom={(text) => typeCustom(conflict.id, text)}
          />
        ))}
        {failed ? (
          <div className="banner warn" role="alert" data-testid="put-on-newer-preview-failed">
            <div className="grow">
              Your choices could not be checked just now, so nothing can be saved yet. What you
              typed is kept. {failed}
            </div>
            <button type="button" className="btn sm" onClick={askAgain}>
              <RefreshCw size={13} /> Try again
            </button>
          </div>
        ) : null}
        {refusal ? (
          <div className="field-error" role="alert" data-testid="put-on-newer-refused">
            {refusal}
          </div>
        ) : null}
        <div className="row">
          <BusyButton
            type="button"
            className="btn sm primary"
            busy={saving}
            busyLabel="Saving…"
            held={!ready}
            aria-describedby={ready ? undefined : 'put-on-newer-left'}
            onClick={save}
            data-testid="put-on-newer-save"
          >
            Put my edits on {versionNameInText(newer)} and save
          </BusyButton>
          <button type="button" className="btn sm" onClick={onCancel}>
            Not now
          </button>
          {ready ? null : (
            <span className="small muted" id="put-on-newer-left">
              {failed
                ? 'Not checked: try again'
                : current
                  ? `${plural(preview.unresolved, 'place')} left to choose`
                  : 'Checking your choices…'}
            </span>
          )}
        </div>
      </div>
    </section>
  );
}
