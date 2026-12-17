/**
 * Resolving conflicts: Main changed after the draft started and some of the
 * same cells or paragraphs changed on both sides. Each conflict is decided
 * here (keep one side, or type the final value where that conflict takes one);
 * the preview of the merged outputs updates with every decision, and Complete
 * merge applies them. The preview shows the conflicts a page at a time: the
 * decisions made on every page are kept, sent and counted, and Merge waits for
 * the preview's word on all of them.
 */
import { useEffect, useRef, useState, type ReactElement } from 'react';
import { Link, useNavigate, useParams } from 'react-router-dom';
import { AlertTriangle, ArrowLeft, CheckCircle2, History, Info } from 'lucide-react';
import {
  decisionsToken,
  getChangeRequest,
  getConflict,
  merge as mergeEndpoint,
  type MergePreview,
} from '../../../shared/api/change-requests';
import { T } from '../../../shared/glossary';
import { refusal } from '../../access';
import { call } from '../../api/call';
import type { ConflictReason } from '../../../shared/api/common';
import type { MergeConflict } from '../../../shared/api/engine';
import {
  conflictReason,
  errorCode,
  LONG_TIME_LIMIT_MS,
  toApiError,
  type ApiError,
} from '../../api/client';
import { CONFLICTS_PAGE } from '../../../shared/api/bounds';
import { useRefusedHere } from '../../components/useRefusedHere';
import { MERGE_WORKED_OUT } from '../change-request/loading-words';
import { customValueRefusal } from '../../typed-refusal';
import { wayOut, type ConflictPlan } from '../../api/conflicts';
import { serverFieldErrors } from '../../identity/form';
import { useAction, useApi } from '../../api/hooks';
import { ImpactPanel, changeLink } from '../../components/Impact';
import { InteractionNotice } from '../../components/Interactions';
import { Notices } from '../../components/Notices';
import { ErrorState, PageState, ReloadFailed } from '../../components/states';
import { useCrumbs } from '../../crumbs';
import { CUSTOM_CHOICE_PREFIX, plural } from '../../format';
import { useToast } from '../../toast';
import { ConflictCard, type WholeAsk } from './ConflictCard';
import { ConflictPager, pageWords } from './ConflictPager';
import {
  chooseOn,
  combinedText,
  decidedOn,
  heldDecisions,
  isDecided,
  NO_DECISIONS,
  undecide,
} from './decisions';
import { MergeFooter, NOT_CARRIED_ID, NOTICES_ID } from './MergeFooter';
import { MergeLosses } from '../../components/MergeLosses';
import { MergedFilePreview } from './MergedFilePreview';
import { CombinedParagraphs } from './CombinedParagraphs';
import { useMergePreview } from './useMergePreview';
import { decideWords } from './typed-value';
import { readAbout, sameAs, useKeyedAttempt } from '../../api/keyed-attempt';
import { AttemptNotice } from '../../components/AttemptNotice';
import { KEPT } from '../../kept';
import { useWarnBeforeLeaving } from '../../components/useWarnBeforeLeaving';
import { decisionCount, keepDecisions, readKeptDecisions } from './kept-decisions';
import { takeLostFocus } from '../../components/focus-landing';

const DECISION_PATH = 'resolutions.';

/** A conflict asked for whole after Main or the draft moved past the page that showed it. */
const MOVED_SINCE_WORDS =
  'This conflict changed since this page was worked out: it is being compared again. Look at it again before deciding.';

/** Where the conflicts still to decide are, when some are on other pages: " (all on other pages)". */
function whereWords(here: number, all: number): string {
  if (here >= all) return '';
  if (here === 0) return ` (${all === 1 ? 'it is' : 'all'} on other pages)`;
  return `: ${here} on this page, ${all - here} on other pages`;
}

/**
 * A merge refused because something moved under the preview is compared again, keeping the
 * decisions whose conflicts did not change; any other refusal is said in the server's words and
 * the page loads again, so it shows the request as it is and no stale "Complete merge" is left.
 */
const ON_CONFLICT: ConflictPlan<'compare-again' | 'load-again'> = {
  head_moved: 'compare-again',
  main_moved: 'compare-again',
  unresolved_conflicts: 'compare-again',
  request_not_open: 'load-again',
  draft_not_active: 'load-again',
  merge_blocked: 'load-again',
  self_check_failed: 'load-again',
  copy_expired: 'load-again',
  already_exists: 'load-again',
  unchanged: 'load-again',
  webhook_inactive: 'load-again',
  // the workspace's combine-words setting, or the conflicts, are not what the preview showed
  changed_since_shown: 'compare-again',
  in_progress: 'load-again',
  other: 'load-again',
};

/** The server's complaints about single decisions (a 400 on `resolutions.<conflict id>`), by id. */
function decisionErrors(error: ApiError): Record<string, string> {
  if (error.status !== 400) return {};
  return Object.fromEntries(
    Object.entries(serverFieldErrors(error)).flatMap(([path, message]) =>
      message && path.startsWith(DECISION_PATH)
        ? [[path.slice(DECISION_PATH.length), message]]
        : [],
    ),
  );
}

/** The versions of Main and of the draft a preview was worked out on, which a merge names. */
type PreviewVersions = Pick<MergePreview, 'mainVersionId' | 'draftVersionId'>;

const versionsOf = (preview: PreviewVersions): PreviewVersions => ({
  mainVersionId: preview.mainVersionId,
  draftVersionId: preview.draftVersionId,
});

const sameVersions = (a: PreviewVersions, b: PreviewVersions): boolean =>
  a.mainVersionId === b.mainVersionId && a.draftVersionId === b.draftVersionId;

/** A conflict fetched whole, for the versions and the cut-short conflict it was fetched for. */
interface Whole {
  on: PreviewVersions;
  shown: string;
  conflict: MergeConflict;
}

/** What moved, in the words for the decisions it dropped. */
function movedWords(reason: ConflictReason | null): string {
  if (reason === 'head_moved') return 'when the draft got a newer version';
  if (reason === 'main_moved') return `when ${T.main} moved on`;
  return 'meanwhile';
}

/** What changed so that a conflict went away: "Main changed". */
function changedWords(reason: ConflictReason | null): string {
  if (reason === 'head_moved') return 'the draft changed';
  if (reason === 'main_moved') return `${T.main} changed`;
  if (reason === 'changed_since_shown') return 'the merge rules or the files changed';
  return `${T.main} or the draft changed`;
}

export function MergePage(): ReactElement {
  const { id } = useParams();
  const navigate = useNavigate();
  const toast = useToast();
  const { busy, run, stillWorking, onStillWorking } = useAction();
  // a merge whose answer was lost keeps its key until the server says what became of it: found
  // done (here, or on coming back after a reload), the request's page shows it merged
  const attempt = useKeyedAttempt(KEPT.keyed('merge', Number(id)), readAbout, () => {
    keepDecisions(Number(id), NO_DECISIONS);
    toast('ok', `Merged into ${T.main}`);
    navigate(`/cr/${id}`);
  });
  const { data: page, error, reload } = useApi(getChangeRequest, id ? { params: { id } } : null);
  /**
   * the decisions made on every page, each checked against its conflict as a page showed it; kept
   * past the tab, so closing it and coming back finds them (said once they are back)
   */
  const [held, setHeld] = useState(() => readKeptDecisions(Number(id)));
  const [keptBack] = useState(() => decisionCount(held));
  const open = page?.cr.status === 'open';
  useEffect(() => {
    // a request no longer open has nothing to merge: what was kept for it goes
    if (page) keepDecisions(Number(id), open ? held : NO_DECISIONS);
  }, [id, page, open, held]);
  // closing the tab now loses nothing, but it asks first while decisions wait to be merged
  useWarnBeforeLeaving(open && decisionCount(held) > 0);
  /** the first conflict of the page asked for */
  const [from, setFrom] = useState(0);
  /** after turning the page, focus lands on its heading once it is in */
  const turned = useRef(false);
  /** conflicts the preview cut short, fetched whole, by id */
  const [wholes, setWholes] = useState<Readonly<Record<string, Whole>>>({});
  const [wholeAsks, setWholeAsks] = useState<Readonly<Record<string, WholeAsk>>>({});
  const [customText, setCustomText] = useState<Readonly<Record<string, string>>>({});
  // the choice each conflict held before its value was typed: erasing the typed value gives it back
  const [beforeTyping, setBeforeTyping] = useState<Readonly<Record<string, string | undefined>>>(
    {},
  );
  /**
   * A merge refused because something changed since the preview it named (Main or the draft moved,
   * the merge rules changed, a conflict went away): the server's words, and that preview. Until
   * the preview asked for again comes, Merge is held.
   */
  const [moved, setMoved] = useState<{
    words: string;
    shown: MergePreview;
    /** what moved: said in the words for the decisions it dropped */
    reason: ConflictReason | null;
  } | null>(null);
  /** after such a refusal, focus lands on what to look at again once the new preview is in */
  const landing = useRef(false);
  const pageRef = useRef<HTMLDivElement>(null);
  /** decisions the server refused, by conflict id, until another is chosen */
  const [refusedDecisions, setRefusedDecisions] = useState<Readonly<Record<string, string>>>({});
  const {
    preview,
    error: previewError,
    askAgain: retry,
  } = useMergePreview(id, held.resolutions, from, held.setAside);
  // each preview as it comes, worked out as it is drawn (not after): the decisions held are checked
  // against its page (kept, set aside or dropped), and a page past the last conflicts (Main moved
  // and took some away) turns back to the last
  const [checkedWith, setCheckedWith] = useState<MergePreview | null>(null);
  // the workspace's combine-words setting as the newest preview found it, once it differs from
  // the one before: conflicts that come or go with it are said to, never left unexplained
  const [combineChanged, setCombineChanged] = useState<boolean | null>(null);
  // a combined paragraph to show in the merged file's preview: a new object each time
  const [showBlock, setShowBlock] = useState<{ block: number } | null>(null);
  if (preview && preview !== checkedWith) {
    setCheckedWith(preview);
    const before = checkedWith?.combineWords;
    const now = preview.combineWords;
    if (typeof before === 'boolean' && typeof now === 'boolean' && before !== now) {
      setCombineChanged(now);
    }
    setHeld((was) => heldDecisions(was, preview));
    if (preview.conflictsFrom === from && from > 0 && from >= preview.conflictCount) {
      setFrom(
        Math.max(0, Math.floor((preview.conflictCount - 1) / CONFLICTS_PAGE) * CONFLICTS_PAGE),
      );
    }
  }
  useEffect(() => {
    if (!turned.current || preview?.conflictsFrom !== from) return;
    turned.current = false;
    pageRef.current?.querySelector<HTMLElement>('[data-testid="conflicts-shown"]')?.focus();
  }, [preview, from]);
  // any answer after the refused one is the comparison made again: the versions may be the same
  const stale = moved !== null && preview === moved.shown;
  // a refusal of the merge stays beside the button, and holds it while the same would be refused
  const refusedHere = useRefusedHere(
    JSON.stringify({ resolutions: held.resolutions, on: preview ? versionsOf(preview) : null }),
    'merge-refused-here',
  );
  useEffect(() => {
    if (!landing.current || moved === null || preview === null || stale) return;
    landing.current = false;
    // the first conflict to decide again, or else the words saying the comparison is new
    pageRef.current
      ?.querySelector<HTMLElement>('[data-decide-again], [data-testid="main-moved"]')
      ?.focus();
  }, [preview, moved, stale]);
  useCrumbs(
    page
      ? [
          { label: page.workspace.name, to: `/w/${page.workspace.id}` },
          { label: `${T.changeRequest} #${page.cr.number}`, to: `/cr/${page.cr.id}` },
          { label: 'Resolve conflicts' },
        ]
      : null,
  );
  if (!page) return <PageState error={error} onRetry={reload} slowly={MERGE_WORKED_OUT} />;
  // too large to merge at once: asking again is refused the same, so no retry; the files can
  // still be compared and reviewed on the request's own page
  if (previewError && errorCode(previewError) === 'too_large') {
    return (
      <div className="page">
        <div className="banner warn" role="alert" data-testid="merge-too-large">
          <div>
            {previewError.message} <Link to={`/cr/${page.cr.id}`}>Back to the changes</Link>
          </div>
        </div>
      </div>
    );
  }
  if (!preview) {
    return (
      <PageState
        error={previewError}
        onRetry={retry}
        label="Combining changes…"
        slowly={MERGE_WORKED_OUT}
      />
    );
  }
  const { conflicts } = preview;
  // as the effect above will hold them, from this drawing on
  const decisions = heldDecisions(held, preview);
  const standing = decisions.resolutions;
  const { dropped } = decisions;
  const token = decisionsToken(standing);
  // the preview's count when it was worked out for these decisions; until then, those held (each
  // one seen on a page of these versions)
  const decided =
    preview.decisions === token
      ? preview.decided
      : Object.values(standing).filter((choice) => isDecided(choice)).length;
  const total = preview.conflictCount;
  const allDecided = decided >= total;
  const undecidedHere = conflicts.filter((c) => !isDecided(standing[c.id])).length;
  const turningTo = preview.conflictsFrom === from ? null : from;
  const setAside = Object.keys(decisions.setAside).length;
  const { lapsed } = decisions;
  // more conflicts than one page shows, or a page past the first
  const paged = total > conflicts.length || preview.conflictsFrom > 0;
  // conflicts are what this page is for; anything else that blocks the merge is shown beside the button
  // undecided conflicts are never among the blockers (the preview counts them apart), and a
  // blocker may quote content that says "conflict": every one is shown
  const blockers = preview.blockers;
  const isDoc = page.file.kind === 'docx';

  const choose = (conflictId: string, choice: string): void => {
    // decided again on the newest comparison: what moved has been dealt with
    if (!stale) setMoved(null);
    setRefusedDecisions(({ [conflictId]: _dropped, ...rest }) => rest);
    setHeld((was) =>
      was.resolutions[conflictId] === choice
        ? was
        : chooseOn(heldDecisions(was, preview), preview, conflictId, choice),
    );
  };
  const turnTo = (next: number): void => {
    turned.current = true;
    setFrom(next);
  };
  // whole only for the versions and the cut-short conflict it was fetched for
  const wholeOf = (conflict: MergeConflict): MergeConflict | undefined => {
    const whole = wholes[conflict.id];
    return whole && sameVersions(whole.on, preview) && whole.shown === decidedOn(conflict)
      ? whole.conflict
      : undefined;
  };
  const showWhole = (conflict: MergeConflict): void => {
    const on = versionsOf(preview);
    const shown = decidedOn(conflict);
    setWholeAsks((was) => ({ ...was, [conflict.id]: { busy: true } }));
    call(getConflict, { params: { id: page.cr.id, conflictId: conflict.id } })
      .then((detail) => {
        if (detail.state !== 'open' || !sameVersions(detail, on)) {
          // Main or the draft moved since this page: compared again, and asked for whole there
          setWholeAsks((was) => ({
            ...was,
            [conflict.id]: { busy: false, error: MOVED_SINCE_WORDS },
          }));
          retry();
          return;
        }
        setWholes((was) => ({ ...was, [conflict.id]: { on, shown, conflict: detail.conflict } }));
        setWholeAsks(({ [conflict.id]: _done, ...rest }) => rest);
      })
      .catch((e: unknown) => {
        const failure = toApiError(e);
        const gone = errorCode(failure) === 'not_found';
        setWholeAsks((was) => ({
          ...was,
          [conflict.id]: { busy: false, error: gone ? MOVED_SINCE_WORDS : failure.message },
        }));
        if (gone) retry();
      });
  };
  const typeCustom = (conflictId: string, text: string): void => {
    setCustomText((current) => ({ ...current, [conflictId]: text }));
    const now = standing[conflictId];
    const typing = now?.startsWith(CUSTOM_CHOICE_PREFIX) ?? false;
    if (!typing) setBeforeTyping((was) => ({ ...was, [conflictId]: now }));
    if (text) {
      choose(conflictId, `${CUSTOM_CHOICE_PREFIX}${text}`);
      return;
    }
    // an empty box decides nothing: back to what was chosen before typing, or to undecided
    const earlier = typing ? beforeTyping[conflictId] : now;
    if (earlier) choose(conflictId, earlier);
    else setHeld((was) => undecide(was, conflictId));
  };
  const merge = (): Promise<boolean> => {
    refusedHere.clear();
    const about = {
      main: preview.mainVersionId,
      head: preview.draftVersionId,
      resolutions: JSON.stringify(standing),
    };
    const key = attempt.begin(about, sameAs(about));
    return run(
      async () => {
        const version = await call(mergeEndpoint, {
          params: { id: page.cr.id },
          idempotencyKey: key,
          onStillWorking,
          // what the person was shown: refused if Main or the draft moved since
          body: {
            resolutions: standing,
            mainVersionId: preview.mainVersionId,
            draftVersionId: preview.draftVersionId,
            // and the setting its conflicts were found with: refused if the workspace's changed
            combineWords: preview.combineWords ?? null,
          },
          // a merge rebuilds a workbook, which can take a while on a large one
          timeLimitMs: LONG_TIME_LIMIT_MS,
        });
        attempt.end();
        keepDecisions(Number(id), NO_DECISIONS);
        setHeld(NO_DECISIONS);
        toast('ok', `Merged into ${T.main} as version ${version.number}`);
        navigate(`/cr/${id}`);
      },
      (e) => {
        if (attempt.failed(e)) return true;
        // a decision the server would not take: said on its own conflict
        const onDecisions = decisionErrors(e);
        if (Object.keys(onDecisions).length) {
          setRefusedDecisions(onDecisions);
          return true;
        }
        // a value typed to decide a conflict that the engine would not read: said on that conflict,
        // with what was typed kept in its box to correct
        const typedWrong = customValueRefusal(e);
        const onConflict =
          typedWrong &&
          conflicts.find((c) => c.sheet === typedWrong.sheet && c.location === typedWrong.addr);
        if (typedWrong && onConflict) {
          setRefusedDecisions({ [onConflict.id]: typedWrong.words });
          return true;
        }
        // too large to merge at once: refused before any work, with what to do instead
        // too large, or ran out of time and not made: said here, in the server's words
        if (errorCode(e) === 'too_large' || errorCode(e) === 'timed_out') {
          refusedHere.say(e);
          return true;
        }
        const way = wayOut(ON_CONFLICT, e);
        if (way === 'compare-again') {
          // compared again at once: decisions on unchanged sides stand, the rest are named
          setMoved({ words: e.message, shown: preview, reason: conflictReason(e) });
          landing.current = true;
          reload();
          retry();
        }
        if (way === 'load-again') {
          // said beside the button, not only in a toast that goes (a self-check's problems and
          // its way through are in the words)
          refusedHere.say(e);
          reload();
          retry();
        }
        return way !== null;
      },
    );
  };

  if (page.cr.status !== 'open') {
    return (
      <div className="page">
        <div
          className="banner info"
          tabIndex={-1}
          ref={takeLostFocus}
          data-testid="request-not-open"
        >
          <Info size={16} /> This change request is {page.cr.status}.{' '}
          <Link to={`/cr/${id}`}>Back</Link>
        </div>
      </div>
    );
  }
  const refused = refusal(page.access, 'merge');
  let footerNote = '';
  if (refused) footerNote = refused;
  else if (blockers.length) footerNote = blockers.join(' ');
  else if (allDecided)
    footerNote = `Merging creates a new version of ${T.main} and closes the request.`;
  // every conflict decided and nothing said against merging: the merged file is being checked
  // for these decisions (asked again after a pause, or still being checked)
  const waiting =
    allDecided &&
    !refused &&
    !previewError &&
    blockers.length === 0 &&
    (preview.decisions !== token || !preview.ready);
  const undecided = Math.max(0, total - decided);
  // each way Merge can be held says its own reason, the first that holds it
  let heldWhy = footerNote;
  if (refused) heldWhy = refused;
  else if (previewError)
    heldWhy = 'Merge waits: the preview could not be worked out. Try again above.';
  else if (stale)
    heldWhy = 'Merge waits while the conflicts are compared with the newest versions.';
  else if (refusedHere.holds)
    heldWhy = 'Merge waits: as things stand it would be refused again, as said above.';
  else if (Object.keys(refusedDecisions).length > 0)
    heldWhy = 'Merge waits until you change the decision that would not be taken, as said on it.';
  else if (waiting) heldWhy = 'Merge waits while the merged file is checked for these decisions.';
  else if (undecided > 0)
    heldWhy = `Decide ${plural(undecided, 'more conflict')} first${whereWords(undecidedHere, undecided)}.`;
  // right after a decision the preview shown is the one from before it: Merge waits for the one
  // worked out for the decisions held now, and for its word that the merge would go through. The
  // page's status says the same, so nothing reads as mergeable while Merge is held
  const canMerge =
    preview.ready &&
    preview.decisions === token &&
    allDecided &&
    blockers.length === 0 &&
    !previewError &&
    !refused &&
    !stale &&
    !refusedHere.holds &&
    // a decision refused as it stands would be refused again, until it is changed
    Object.keys(refusedDecisions).length === 0;
  return (
    <div className="page" style={{ maxWidth: 1100 }} ref={pageRef}>
      <ReloadFailed error={error} onRetry={reload} />
      <div className="ph">
        <div className="grow">
          <h1>Resolve conflicts</h1>
          <div className="sub">
            <Link to={`/cr/${id}`}>
              <ArrowLeft size={13} /> #{page.cr.number} {page.cr.title}
            </Link>
          </div>
        </div>
      </div>
      <Notices notices={preview.notices} className="mb" id={NOTICES_ID} />
      {combineChanged !== null && combineChanged === preview.combineWords ? (
        <output className="banner info mb" data-testid="combine-words-changed">
          <Info size={16} />
          <span>
            {combineChanged
              ? 'The workspace now combines edits to different sentences of one paragraph, so the merge was worked out again: such paragraphs are combined, not asked about.'
              : 'The workspace no longer combines edits to different sentences of one paragraph, so the merge was worked out again: such paragraphs are now conflicts to decide.'}
          </span>
        </output>
      ) : null}
      <div className="banner info mb">
        <Info size={16} />
        <div>
          {T.main} changed after this draft started. Everything that does not clash has been
          combined automatically
          {combinedText(preview.stats, isDoc)}.{total > 0 ? ` ${decideWords(conflicts)}` : ''}
        </div>
      </div>
      {preview.combined?.length ? (
        <CombinedParagraphs
          combined={preview.combined}
          count={preview.combinedCount}
          onShow={refused ? undefined : (block) => setShowBlock({ block })}
        />
      ) : null}
      {preview.impact ? (
        <div className="mb">
          <ImpactPanel
            impact={preview.impact}
            rule={preview.rule}
            title={
              allDecided
                ? 'Outputs after merging with these decisions'
                : 'What this does to the outputs'
            }
            testId="merge-impact"
            linkFor={changeLink(Number(id))}
          />
        </div>
      ) : null}
      <InteractionNotice data={preview.interactions} />
      {preview.writer?.writer === 'rebuild' ? (
        <div className="notice mb" data-testid="rebuild-notice">
          <AlertTriangle size={16} />{' '}
          <div>
            <b>The merged file will be rebuilt, not patched.</b> {preview.writer.notices.join(' ')}
          </div>
        </div>
      ) : null}
      {total === 0 ? (
        <div
          className={`banner ${canMerge ? 'ok' : waiting ? 'info' : 'warn'} mb`}
          data-testid="no-conflicts"
        >
          {canMerge ? <CheckCircle2 size={16} /> : <AlertTriangle size={16} />}
          <span>
            {canMerge
              ? 'No conflicts: this can be merged directly.'
              : // why is said once, beside Merge (the footer), from the same state as here
                'No conflicts to decide, but Merge is held: why is beside the Merge button.'}
          </span>
        </div>
      ) : null}
      {total > 0 ? (
        <h2 className="h3 mb" tabIndex={-1} data-testid="conflicts-shown">
          {pageWords(preview.conflictsFrom, conflicts.length, total)}
        </h2>
      ) : null}
      {paged ? (
        <ConflictPager
          from={preview.conflictsFrom}
          shown={conflicts.length}
          total={total}
          turningTo={turningTo}
          onTurn={turnTo}
          place="top"
        />
      ) : null}
      {keptBack > 0 && decisionCount(decisions) > 0 ? (
        <output className="banner info mb" data-testid="decisions-restored">
          <History size={16} />
          <span>
            Your {plural(keptBack, 'decision')} from before {keptBack === 1 ? 'is' : 'are'} back,
            not merged yet. Each is checked against the conflicts as they stand now.
          </span>
        </output>
      ) : null}
      {lapsed > 0 ? (
        <output className="banner info mb" data-testid="decisions-lapsed">
          <Info size={16} />
          <span>
            {plural(lapsed, 'decision')} you made no longer {lapsed === 1 ? 'applies' : 'apply'}{' '}
            because {changedWords(moved?.reason ?? null)}:{' '}
            {lapsed === 1 ? 'its conflict is' : 'their conflicts are'} gone, so{' '}
            {lapsed === 1 ? 'it was' : 'they were'} dropped.
          </span>
        </output>
      ) : null}
      {setAside > 0 ? (
        <div className="banner warn mb" data-testid="set-aside">
          <AlertTriangle size={16} />
          <span>
            {plural(setAside, 'decision')} you made on other pages {setAside === 1 ? 'is' : 'are'}{' '}
            kept, but not counted or sent until you see {setAside === 1 ? 'its' : 'their'} page
            again: {movedWords(moved?.reason ?? null)}, the conflicts were compared again.
          </span>
        </div>
      ) : null}
      {conflicts.map((conflict, index) => (
        <ConflictCard
          key={conflict.id}
          conflict={conflict}
          whole={wholeOf(conflict)}
          wholeAsk={wholeAsks[conflict.id]}
          onShowWhole={() => showWhole(conflict)}
          number={preview.conflictsFrom + index + 1}
          choice={standing[conflict.id]}
          customText={customText[conflict.id] ?? ''}
          onChoose={(choice) => choose(conflict.id, choice)}
          onCustom={(text) => typeCustom(conflict.id, text)}
          refusal={refusedDecisions[conflict.id]}
          decideAgain={dropped.some((c) => c.id === conflict.id)}
        />
      ))}
      {paged ? (
        <ConflictPager
          from={preview.conflictsFrom}
          shown={conflicts.length}
          total={total}
          turningTo={turningTo}
          onTurn={turnTo}
          place="bottom"
        />
      ) : null}
      {dropped.length > 0 ? (
        <div
          className="banner warn mb"
          role="alert"
          data-testid="decide-again"
          tabIndex={-1}
          ref={takeLostFocus}
        >
          <AlertTriangle size={16} />
          <span>
            {plural(dropped.length, 'conflict')} you had decided changed{' '}
            {movedWords(moved?.reason ?? null)} ({dropped.map((c) => c.name).join(', ')}), so{' '}
            {dropped.length === 1 ? 'that decision was' : 'those decisions were'} dropped: look at{' '}
            {dropped.length === 1 ? 'it' : 'them'} again and decide.
          </span>
        </div>
      ) : null}
      {moved ? (
        <div
          className="banner warn mb"
          role="alert"
          data-testid="main-moved"
          tabIndex={-1}
          ref={takeLostFocus}
        >
          <AlertTriangle size={16} />
          <div className="grow">
            {moved.words}{' '}
            {stale
              ? 'Comparing again with the newest versions…'
              : 'Compared again with the newest versions below: look at them before merging.'}
          </div>
        </div>
      ) : null}
      {previewError ? (
        <div className="mb">
          <ErrorState error={previewError} onRetry={retry} />
        </div>
      ) : null}
      {/* what Main becomes with these decisions; asking needs the right to merge, as merging does */}
      {refused ? null : (
        <MergedFilePreview
          crId={Number(id)}
          versions={{ main: preview.mainVersionId, draft: preview.draftVersionId }}
          resolutions={standing}
          show={showBlock}
        />
      )}
      {preview.notCarried?.length ? (
        <div className="card mb" id={NOT_CARRIED_ID} tabIndex={-1}>
          <div className="card-b">
            <MergeLosses
              notCarried={preview.notCarried}
              notCarriedCount={preview.notCarriedCount}
              merged={false}
            />
          </div>
        </div>
      ) : null}
      {refusedHere.banner}
      <AttemptNotice
        outcome={attempt.outcome}
        onCheckAgain={attempt.checkAgain}
        onClear={attempt.end}
        what="merge"
        check={{ link: { words: 'See the file’s versions', href: `/f/${page.file.id}` } }}
        testId="merge-attempt"
      />
      <MergeFooter
        decided={Math.min(decided, total)}
        total={total}
        note={footerNote}
        noticeCount={preview.notices?.length ?? 0}
        notCarriedCount={
          preview.notCarried?.length ? (preview.notCarriedCount ?? preview.notCarried.length) : null
        }
        // a preview that failed to update may not reflect the latest decisions
        waiting={waiting}
        heldWhy={heldWhy}
        canMerge={canMerge}
        busy={busy}
        stillWorking={stillWorking}
        onMerge={() => void merge()}
      />
    </div>
  );
}
