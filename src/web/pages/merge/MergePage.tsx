/**
 * Resolving conflicts: Main changed after the draft started and some of the
 * same cells or paragraphs changed on both sides. Each conflict is decided
 * here (keep one side, or type the final value); the preview of the merged
 * outputs updates with every decision, and Complete merge applies them.
 */
import { useState, type ReactElement } from 'react';
import { Link, useNavigate, useParams } from 'react-router-dom';
import { AlertTriangle, ArrowLeft, CheckCircle2, Info } from 'lucide-react';
import { getChangeRequest, merge as mergeEndpoint } from '../../../shared/api/change-requests';
import { T } from '../../../shared/glossary';
import { mergeRefusal } from '../../access';
import { call } from '../../api/call';
import { LONG_TIME_LIMIT_MS, conflictReason, type ApiError } from '../../api/client';
import { serverFieldErrors } from '../../identity/form';
import { useAction, useApi } from '../../api/hooks';
import { ImpactPanel, changeLink } from '../../components/Impact';
import { InteractionNotice } from '../../components/Interactions';
import { Notices } from '../../components/Notices';
import { ErrorState, PageState, ReloadFailed } from '../../components/states';
import { useCrumbs } from '../../crumbs';
import { CUSTOM_CHOICE_PREFIX } from '../../format';
import { useToast } from '../../toast';
import { ConflictCard } from './ConflictCard';
import { combinedText, isDecided, type Resolutions } from './decisions';
import { MergeFooter } from './MergeFooter';
import { useMergePreview } from './useMergePreview';

const DECISION_PATH = 'resolutions.';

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

export function MergePage(): ReactElement {
  const { id } = useParams();
  const navigate = useNavigate();
  const toast = useToast();
  const { busy, run } = useAction();
  const { data: page, error, reload } = useApi(getChangeRequest, id ? { params: { id } } : null);
  const [resolutions, setResolutions] = useState<Resolutions>({});
  const [customText, setCustomText] = useState<Readonly<Record<string, string>>>({});
  /** why the last merge was refused when Main (or the request) changed since this preview */
  const [moved, setMoved] = useState<string | null>(null);
  /** decisions the server refused, by conflict id, until another is chosen */
  const [refusedDecisions, setRefusedDecisions] = useState<Readonly<Record<string, string>>>({});
  const { preview, error: previewError } = useMergePreview(id, resolutions);
  // the same decisions as a new object, so the preview is asked for again
  const retry = (): void => setResolutions((current) => ({ ...current }));
  useCrumbs(
    page
      ? [
          { label: page.workspace.name, to: `/w/${page.workspace.id}` },
          { label: `${T.changeRequest} #${page.cr.number}`, to: `/cr/${page.cr.id}` },
          { label: 'Resolve conflicts' },
        ]
      : null,
  );
  if (!page) return <PageState error={error} onRetry={reload} />;
  if (!preview) {
    return <PageState error={previewError} onRetry={retry} label="Combining changes…" />;
  }
  const { conflicts } = preview;
  const decided = conflicts.filter((c) => isDecided(resolutions[c.id])).length;
  const allDecided = decided === conflicts.length;
  // conflicts are what this page is for; anything else that blocks the merge is shown beside the button
  const otherBlockers = preview.blockers.filter((b) => !/conflict/i.test(b));
  const isDoc = page.file.kind === 'docx';

  const choose = (conflictId: string, choice: string): void => {
    setRefusedDecisions(({ [conflictId]: _dropped, ...rest }) => rest);
    setResolutions((current) =>
      current[conflictId] === choice ? current : { ...current, [conflictId]: choice },
    );
  };
  const typeCustom = (conflictId: string, text: string): void => {
    setCustomText((current) => ({ ...current, [conflictId]: text }));
    choose(conflictId, `${CUSTOM_CHOICE_PREFIX}${text}`);
  };
  const merge = (): Promise<boolean> =>
    run(
      async () => {
        const version = await call(mergeEndpoint, {
          params: { id: page.cr.id },
          body: { resolutions },
          // a merge rebuilds a workbook, which can take a while on a large one
          timeLimitMs: LONG_TIME_LIMIT_MS,
        });
        toast('ok', `Merged into ${T.main} as version ${version.number}`);
        navigate(`/cr/${id}`);
      },
      (e) => {
        // a decision the server would not take: said on its own conflict
        const onDecisions = decisionErrors(e);
        if (Object.keys(onDecisions).length) {
          setRefusedDecisions(onDecisions);
          return true;
        }
        // the preview is out of date; comparing again keeps the decisions made so far
        const reason = conflictReason(e);
        if (reason !== 'main_moved' && reason !== 'head_moved' && reason !== 'unresolved_conflicts')
          return false;
        setMoved(e.message);
        return true;
      },
    );
  const compareAgain = (): void => {
    setMoved(null);
    reload();
    retry();
  };

  if (page.cr.status !== 'open') {
    return (
      <div className="page">
        <div className="banner info">
          <Info size={16} /> This change request is {page.cr.status}.{' '}
          <Link to={`/cr/${id}`}>Back</Link>
        </div>
      </div>
    );
  }
  const refused = mergeRefusal(page.access, page.workspace);
  let footerNote = '';
  if (refused) footerNote = refused;
  else if (otherBlockers.length) footerNote = otherBlockers.join(' ');
  else if (allDecided)
    footerNote = `Merging creates a new version of ${T.main} and closes the request.`;
  return (
    <div className="page" style={{ maxWidth: 1100 }}>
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
          {combinedText(preview.stats, isDoc)}. For each item below, choose which version to keep,
          or type the final value.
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
          choice={resolutions[conflict.id]}
          customText={customText[conflict.id] ?? ''}
          onChoose={(choice) => choose(conflict.id, choice)}
          onCustom={(text) => typeCustom(conflict.id, text)}
          refusal={refusedDecisions[conflict.id]}
        />
      ))}
      {moved ? (
        <div className="banner warn mb" role="alert" data-testid="main-moved">
          <AlertTriangle size={16} />
          <div className="grow">{moved}</div>
          <button type="button" className="btn sm" onClick={compareAgain}>
            Compare again
          </button>
        </div>
      ) : null}
      {previewError ? (
        <div className="mb">
          <ErrorState error={previewError} onRetry={retry} />
        </div>
      ) : null}
      <MergeFooter
        decided={decided}
        total={conflicts.length}
        note={footerNote}
        notices={preview.notices ?? []}
        // a preview that failed to update may not reflect the latest decisions
        canMerge={allDecided && otherBlockers.length === 0 && !previewError && !refused && !moved}
        busy={busy}
        onMerge={() => void merge()}
      />
    </div>
  );
}
