/** The merge box of an open request: each condition for merging, and Merge or Resolve conflicts. */
import type { ReactElement } from 'react';
import { Link, useNavigate } from 'react-router-dom';
import { AlertTriangle, Check, GitMerge } from 'lucide-react';
import type { ChangeRequestPageData } from '../../../../shared/api/change-requests';
import type { VersionView } from '../../../../shared/api/records';
import { T } from '../../../../shared/glossary';
import { LONG_TIME_LIMIT_MS, request, type ApiError } from '../../../api/client';
import { useAction } from '../../../api/hooks';
import { InteractionNotice } from '../../../components/Interactions';
import { useToast } from '../../../toast';
import {
  ChecksCondition,
  Condition,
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

export function OpenMergeBox({
  data,
  reload,
}: {
  data: ChangeRequestPageData;
  reload: () => void;
}): ReactElement {
  const toast = useToast();
  const navigate = useNavigate();
  const merging = useAction();
  const closing = useAction();
  const busy = merging.busy || closing.busy;
  const { cr, rule, merge: mergeState } = data;
  const conflicts = mergeState.conflicts;
  const otherBlockers = data.blockers.length > 0;
  const status = mainStatus(mergeState);
  const merge = (): Promise<boolean> =>
    merging.run(
      async () => {
        const version = await request<VersionView>(`/change-requests/${cr.id}/merge`, {
          body: { resolutions: {} },
          // a merge rebuilds a workbook, which can take a while on a large one
          timeLimitMs: LONG_TIME_LIMIT_MS,
        });
        toast('ok', `Merged into ${T.main} as version ${version.number}`);
        reload();
      },
      (e) => {
        // Main moved and now conflicts: decide them on the merge page
        if (!hasConflicts(e)) return false;
        navigate(`/cr/${cr.id}/merge`);
        return true;
      },
    );
  const close = (): Promise<boolean> =>
    closing.run(async () => {
      await request(`/change-requests/${cr.id}/close`, { method: 'POST' });
      reload();
    });
  return (
    <div className="merge-box" data-testid="merge-box">
      <ReviewCondition data={data} />
      {data.requireChecks ? <ChecksCondition data={data} /> : null}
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
      <Condition
        tone={conflicts ? 'warn' : 'ok'}
        icon={conflicts ? <AlertTriangle size={16} /> : <Check size={16} />}
        title={<b data-testid="merge-status">{status.title}</b>}
        detail={status.detail}
      />
      <div className="mb-row" style={{ background: 'var(--surface-2)' }}>
        {conflicts ? (
          <Link className="btn merge" to={`/cr/${cr.id}/merge`} data-testid="resolve-conflicts">
            <GitMerge size={15} /> Resolve conflicts{otherBlockers ? '' : ' and merge'}
          </Link>
        ) : (
          <button
            type="button"
            className="btn merge"
            disabled={otherBlockers || busy}
            onClick={() => void merge()}
            data-testid="merge-button"
          >
            <GitMerge size={15} /> {merging.busy ? 'Merging…' : T.merge}
          </button>
        )}
        <span className="grow small muted" style={{ alignSelf: 'center' }}>
          {otherBlockers ? data.blockers.join(' ') : ''}
        </span>
        <button type="button" className="btn sm ghost" disabled={busy} onClick={() => void close()}>
          {closing.busy ? 'Closing…' : 'Close request'}
        </button>
      </div>
    </div>
  );
}
