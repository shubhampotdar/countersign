/**
 * Resolving conflicts: Main changed after the draft started and some of the
 * same cells or paragraphs changed on both sides. Each conflict is decided
 * here (keep one side, or type the final value where that conflict takes one);
 * the preview of the merged outputs updates with every decision, and Complete
 * merge applies them.
 */
import { useEffect, useRef, useState, type ReactElement } from 'react';
import { Link, useNavigate, useParams } from 'react-router-dom';
import { AlertTriangle, ArrowLeft, CheckCircle2, Info } from 'lucide-react';
import {
  decisionsToken,
  getChangeRequest,
  merge as mergeEndpoint,
  type MergePreview,
} from '../../../shared/api/change-requests';
import { T } from '../../../shared/glossary';
import { refusal } from '../../access';
import { call } from '../../api/call';
import type { ConflictReason } from '../../../shared/api/common';
import { conflictReason, errorCode, LONG_TIME_LIMIT_MS, type ApiError } from '../../api/client';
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
import { conflictPlace, CUSTOM_CHOICE_PREFIX, plural } from '../../format';
import { useToast } from '../../toast';
import { ConflictCard } from './ConflictCard';
import {
  combinedText,
  decidedOn,
  isDecided,
  standingDecisions,
  type Resolutions,
} from './decisions';
import { MergeFooter } from './MergeFooter';
import { useMergePreview } from './useMergePreview';
import { decideWords } from './typed-value';
import { readAbout, sameAs, useKeyedAttempt } from '../../api/keyed-attempt';
import { AttemptNotice } from '../../components/AttemptNotice';
import { KEPT } from '../../kept';
import { takeLostFocus } from '../../components/focus-landing';

const DECISION_PATH = 'resolutions.';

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
  changed_since_shown: 'load-again',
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

/** What moved, in the words for the decisions it dropped. */
function movedWords(reason: ConflictReason | null): string {
  if (reason === 'head_moved') return 'when the draft got a newer version';
  if (reason === 'main_moved') return `when ${T.main} moved on`;
  return 'meanwhile';
}

export function MergePage(): ReactElement {
  const { id } = useParams();
  const navigate = useNavigate();
  const toast = useToast();
  const { busy, run, stillWorking, onStillWorking } = useAction();
  // a merge whose answer was lost keeps its key until the server says what became of it: found
  // done (here, or on coming back after a reload), the request's page shows it merged
  const attempt = useKeyedAttempt(KEPT.keyed('merge', Number(id)), readAbout, () => {
    toast('ok', `Merged into ${T.main}`);
    navigate(`/cr/${id}`);
  });
  const { data: page, error, reload } = useApi(getChangeRequest, id ? { params: { id } } : null);
  const [resolutions, setResolutions] = useState<Resolutions>({});
  const [customText, setCustomText] = useState<Readonly<Record<string, string>>>({});
  // the choice each conflict held before its value was typed: erasing the typed value gives it back
  const [beforeTyping, setBeforeTyping] = useState<Readonly<Record<string, string | undefined>>>(
    {},
  );
  /** each decision's conflict as it was when the decision was made */
  const [madeOn, setMadeOn] = useState<Readonly<Record<string, string>>>({});
  /**
   * A merge refused because Main or the draft moved since the preview it named: the server's
   * words, and the versions that preview was worked out on. Until a preview of newer versions
   * comes, Merge is held.
   */
  const [moved, setMoved] = useState<{
    words: string;
    on: PreviewVersions;
    /** what moved: said in the words for the decisions it dropped */
    reason: ConflictReason | null;
  } | null>(null);
  /** after such a refusal, focus lands on what to look at again once the new preview is in */
  const landing = useRef(false);
  const pageRef = useRef<HTMLDivElement>(null);
  /** decisions the server refused, by conflict id, until another is chosen */
  const [refusedDecisions, setRefusedDecisions] = useState<Readonly<Record<string, string>>>({});
  const { preview, error: previewError, askAgain: retry } = useMergePreview(id, resolutions);
  const stale = moved !== null && preview !== null && sameVersions(preview, moved.on);
  // a refusal of the merge stays beside the button, and holds it while the same would be refused
  const refusedHere = useRefusedHere(
    JSON.stringify({ resolutions, on: preview ? versionsOf(preview) : null }),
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
  const { standing, dropped } = standingDecisions(resolutions, madeOn, conflicts);
  const decided = conflicts.filter((c) => isDecided(standing[c.id])).length;
  const allDecided = decided === conflicts.length;
  // conflicts are what this page is for; anything else that blocks the merge is shown beside the button
  // undecided conflicts are never among the blockers (the preview counts them apart), and a
  // blocker may quote content that says "conflict": every one is shown
  const blockers = preview.blockers;
  const isDoc = page.file.kind === 'docx';

  const choose = (conflictId: string, choice: string): void => {
    // decided again on the newest comparison: what moved has been dealt with
    if (!stale) setMoved(null);
    setRefusedDecisions(({ [conflictId]: _dropped, ...rest }) => rest);
    const conflict = conflicts.find((c) => c.id === conflictId);
    if (conflict) setMadeOn((was) => ({ ...was, [conflictId]: decidedOn(conflict) }));
    setResolutions((current) =>
      current[conflictId] === choice ? current : { ...current, [conflictId]: choice },
    );
  };
  const typeCustom = (conflictId: string, text: string): void => {
    setCustomText((current) => ({ ...current, [conflictId]: text }));
    const held = resolutions[conflictId];
    const typing = held?.startsWith(CUSTOM_CHOICE_PREFIX) ?? false;
    if (!typing) setBeforeTyping((was) => ({ ...was, [conflictId]: held }));
    if (text) {
      choose(conflictId, `${CUSTOM_CHOICE_PREFIX}${text}`);
      return;
    }
    // an empty box decides nothing: back to what was chosen before typing, or to undecided
    const earlier = typing ? beforeTyping[conflictId] : held;
    if (earlier) choose(conflictId, earlier);
    else setResolutions(({ [conflictId]: _typed, ...rest }) => rest);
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
          },
          // a merge rebuilds a workbook, which can take a while on a large one
          timeLimitMs: LONG_TIME_LIMIT_MS,
        });
        attempt.end();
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
          setMoved({ words: e.message, on: versionsOf(preview), reason: conflictReason(e) });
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
    (preview.decisions !== decisionsToken(resolutions) || !preview.ready);
  const undecided = conflicts.length - decided;
  let heldWhy = footerNote;
  if (waiting) heldWhy = 'Merge waits while the merged file is checked for these decisions.';
  else if (undecided > 0) heldWhy = `Decide ${plural(undecided, 'more conflict')} first.`;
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
      <Notices notices={preview.notices} className="mb" />
      <div className="banner info mb">
        <Info size={16} />
        <div>
          {T.main} changed after this draft started. Everything that does not clash has been
          combined automatically
          {combinedText(preview.stats, isDoc)}. {decideWords(conflicts)}
        </div>
      </div>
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
      {conflicts.length === 0 ? (
        <div className="banner ok mb">
          <CheckCircle2 size={16} /> No conflicts: this can be merged directly.
        </div>
      ) : null}
      {conflicts.map((conflict, index) => (
        <ConflictCard
          key={conflict.id}
          conflict={conflict}
          number={index + 1}
          choice={standing[conflict.id]}
          customText={customText[conflict.id] ?? ''}
          onChoose={(choice) => choose(conflict.id, choice)}
          onCustom={(text) => typeCustom(conflict.id, text)}
          refusal={refusedDecisions[conflict.id]}
          decideAgain={dropped.some((c) => c.id === conflict.id)}
        />
      ))}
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
            {movedWords(moved?.reason ?? null)} (
            {dropped.map((c) => c.label ?? conflictPlace(c)).join(', ')}), so{' '}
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
        decided={decided}
        total={conflicts.length}
        note={footerNote}
        notices={preview.notices ?? []}
        notCarried={preview.notCarried}
        notCarriedCount={preview.notCarriedCount}
        // a preview that failed to update may not reflect the latest decisions
        waiting={waiting}
        heldWhy={heldWhy}
        canMerge={
          // right after a decision the preview shown is the one from before it: Merge waits for the
          // one worked out for the decisions held now, and for its word that the merge would go through
          preview.ready &&
          preview.decisions === decisionsToken(resolutions) &&
          allDecided &&
          blockers.length === 0 &&
          !previewError &&
          !refused &&
          !stale &&
          !refusedHere.holds &&
          // a decision refused as it stands would be refused again, until it is changed
          Object.keys(refusedDecisions).length === 0
        }
        busy={busy}
        stillWorking={stillWorking}
        onMerge={() => void merge()}
      />
    </div>
  );
}
