/** The merge box of an open request: each condition for merging, and Merge or Resolve conflicts. */
import type { ReactElement } from 'react';
import { Link, useNavigate } from 'react-router-dom';
import { AlertTriangle, Check, GitMerge } from 'lucide-react';
import {
  closeChangeRequest,
  merge as mergeEndpoint,
  type ChangeRequestPageData,
} from '../../../../shared/api/change-requests';
import { can, refusal } from '../../../access';
import { call } from '../../../api/call';
import { wayOut, type ConflictPlan } from '../../../api/conflicts';
import { T } from '../../../../shared/glossary';
import { errorCode, LONG_TIME_LIMIT_MS, type ApiError } from '../../../api/client';
import { useAction } from '../../../api/hooks';
import { useRefusedHere } from '../../../components/useRefusedHere';
import { InteractionNotice } from '../../../components/Interactions';
import { useToast } from '../../../toast';
import {
  ChecksCondition,
  ExpectedChecksCondition,
  Condition,
  MergeCannot,
  ReviewCondition,
  RuleCondition,
  mainStatus,
} from './conditions';

/** The server refuses a merge that has conflicts and lists them in the error body. */
function hasConflicts({ body }: ApiError): boolean {
  return (
    typeof body === 'object' && body !== null && 'conflicts' in body && Boolean(body.conflicts)
  );
}

/** A merge refused for conflicts goes to the merge page to decide them; any other is loaded again. */
const ON_MERGE_CONFLICT: ConflictPlan<'decide' | 'load-again'> = {
  head_moved: 'load-again',
  main_moved: 'load-again',
  request_not_open: 'load-again',
  draft_not_active: 'load-again',
  copy_expired: 'load-again',
  merge_blocked: 'load-again',
  unresolved_conflicts: 'decide',
  self_check_failed: 'load-again',
  already_exists: 'load-again',
  unchanged: 'load-again',
  webhook_inactive: 'load-again',
  changed_since_shown: 'load-again',
  in_progress: 'load-again',
  other: 'load-again',
};

/** Closing refused (merged or closed meanwhile, or anything else): the page is loaded again. */
const ON_CLOSE_CONFLICT: ConflictPlan<'load-again'> = {
  head_moved: 'load-again',
  main_moved: 'load-again',
  request_not_open: 'load-again',
  draft_not_active: 'load-again',
  copy_expired: 'load-again',
  merge_blocked: 'load-again',
  unresolved_conflicts: 'load-again',
  self_check_failed: 'load-again',
  already_exists: 'load-again',
  unchanged: 'load-again',
  webhook_inactive: 'load-again',
  changed_since_shown: 'load-again',
  in_progress: 'load-again',
  other: 'load-again',
};

export function OpenMergeBox({
  data,
  reload,
  askAgain = reload,
}: {
  data: ChangeRequestPageData;
  reload: () => void;
  /** load again, asking the server to try work that stopped now; a plain reload when absent */
  askAgain?: () => void;
}): ReactElement {
  const toast = useToast();
  const navigate = useNavigate();
  const merging = useAction();
  const closing = useAction();
  const busy = merging.busy || closing.busy;
  const { cr, rule, merge: mergeState } = data;
  const conflicts = mergeState.conflicts;
  const refused = refusal(data.access, 'merge');
  // the merge could not be worked out: said in its own place (it is also the first blocker)
  const cannot = data.mergeRefusal;
  const blockers = cannot ? data.blockers.filter((b) => b !== cannot.message) : data.blockers;
  const otherBlockers = blockers.length > 0;
  const status = mainStatus(mergeState);
  // a refused merge or close stays in the box, beside its button, held while it would be again
  const mergeRefused = useRefusedHere(
    JSON.stringify({ main: data.main.id, head: data.head.id }),
    'merge-refused-here',
  );
  const closeRefused = useRefusedHere(cr.status, 'close-refused-here');
  const merge = (): Promise<boolean> => {
    mergeRefused.clear();
    return merging.run(
      async () => {
        const version = await call(mergeEndpoint, {
          params: { id: cr.id },
          onStillWorking: merging.onStillWorking,
          // the versions on the page: refused if Main or the draft moved since
          body: { resolutions: {}, mainVersionId: data.main.id, draftVersionId: data.head.id },
          // a merge rebuilds a workbook, which can take a while on a large one
          timeLimitMs: LONG_TIME_LIMIT_MS,
        });
        toast('ok', `Merged into ${T.main} as version ${version.number}`);
        reload();
      },
      (e) => {
        // Main moved and now conflicts: decide them on the merge page
        if (hasConflicts(e)) {
          navigate(`/cr/${cr.id}/merge`);
          return true;
        }
        // too large to merge at once: refused before any work, with what to do instead
        if (errorCode(e) === 'too_large') {
          mergeRefused.say(e);
          return true;
        }
        const way = wayOut(ON_MERGE_CONFLICT, e);
        if (way === 'decide') {
          toast('error', e.message);
          navigate(`/cr/${cr.id}/merge`);
        }
        // Main moved (or the request changed) since this page was loaded: say so, and load it
        // again so what is merged next is compared with Main as it is now
        if (way === 'load-again') {
          mergeRefused.say(e);
          reload();
        }
        return way !== null;
      },
    );
  };
  const close = (): Promise<boolean> => {
    closeRefused.clear();
    return closing.run(
      async () => {
        await call(closeChangeRequest, { params: { id: cr.id } });
        reload();
      },
      (e) => {
        // merged or closed meanwhile, or any other 409: the page as it is now shows what is left
        if (wayOut(ON_CLOSE_CONFLICT, e) === null) return false;
        closeRefused.say(e);
        reload();
        return true;
      },
    );
  };
  return (
    <div className="merge-box" data-testid="merge-box">
      <ReviewCondition data={data} />
      {data.requireChecks ? <ChecksCondition data={data} /> : null}
      <ExpectedChecksCondition data={data} />
      {rule?.applies && rule.triggered.length > 0 ? <RuleCondition rule={rule} /> : null}
      {data.interactions ? (
        <div className="mb-row">
          <span className="mb-ic warn">
            <AlertTriangle size={16} />
          </span>
          <InteractionNotice data={data.interactions} compact />
        </div>
      ) : null}
      {data.writerPlan?.writer === 'rebuild' ? (
        <Condition
          testId="rebuild-notice"
          tone="warn"
          icon={<AlertTriangle size={16} />}
          title={<b>The merged file will be rebuilt, not patched</b>}
          detail={data.writerPlan.notices.join(' ')}
        />
      ) : null}
      {cannot ? (
        <MergeCannot refusal={cannot} onAskAgain={askAgain} />
      ) : (
        <Condition
          tone={conflicts ? 'warn' : 'ok'}
          icon={conflicts ? <AlertTriangle size={16} /> : <Check size={16} />}
          title={<b data-testid="merge-status">{status.title}</b>}
          detail={status.detail}
        />
      )}
      {mergeRefused.banner}
      {closeRefused.banner}
      <div className="mb-row" style={{ background: 'var(--surface-2)' }}>
        {cannot ? null : conflicts && !refused ? (
          <Link className="btn merge" to={`/cr/${cr.id}/merge`} data-testid="resolve-conflicts">
            <GitMerge size={15} /> Resolve conflicts{otherBlockers ? '' : ' and merge'}
          </Link>
        ) : (
          <button
            type="button"
            className="btn merge"
            disabled={otherBlockers || busy || refused !== null || mergeRefused.holds}
            aria-describedby={refused ? 'merge-refused' : undefined}
            onClick={() => void merge()}
            data-testid="merge-button"
          >
            <GitMerge size={15} />{' '}
            {merging.busy ? (merging.stillWorking ? 'Still merging…' : 'Merging…') : T.merge}
          </button>
        )}
        <span className="grow small muted" style={{ alignSelf: 'center' }}>
          {refused ? (
            <span id="merge-refused" data-testid="merge-refused">
              {refused}{' '}
            </span>
          ) : null}
          {otherBlockers ? blockers.join(' ') : ''}
        </span>
        {can(data.access, 'contribute') ? (
          <button
            type="button"
            className="btn sm ghost"
            disabled={busy}
            onClick={() => void close()}
          >
            {closing.busy ? 'Closing…' : 'Close request'}
          </button>
        ) : null}
      </div>
    </div>
  );
}
