/**
 * The merge box at the end of the conversation: for an open request, each
 * condition for merging (reviews, checks, the impact rule, conflicts with
 * Main) and the Merge button; for a merged one, the result and its
 * self-check; for a closed one, Reopen.
 */
import type { ReactElement } from 'react';
import { RotateCcw, XCircle } from 'lucide-react';
import {
  reopenChangeRequest,
  type ChangeRequestPageData,
} from '../../../../shared/api/change-requests';
import { can } from '../../../access';
import { call } from '../../../api/call';
import { wayOut, type ConflictPlan } from '../../../api/conflicts';
import { useAction } from '../../../api/hooks';
import { useToast } from '../../../toast';
import { MergedBox } from './MergedBox';
import { OpenMergeBox } from './OpenMergeBox';

export function MergeBox({
  data,
  reload,
}: {
  data: ChangeRequestPageData;
  reload: () => void;
}): ReactElement {
  if (data.cr.status === 'merged') return <MergedBox data={data} />;
  if (data.cr.status === 'closed') {
    return (
      <ClosedBox crId={data.cr.id} canReopen={can(data.access, 'contribute')} reload={reload} />
    );
  }
  return <OpenMergeBox data={data} reload={reload} />;
}

/** Any refusal of a reopen (another request open on the draft, the draft gone): loaded again. */
const ON_REOPEN_CONFLICT: ConflictPlan<'load-again'> = {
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
  other: 'load-again',
};

function ClosedBox({
  crId,
  canReopen,
  reload,
}: {
  crId: number;
  canReopen: boolean;
  reload: () => void;
}): ReactElement {
  const { busy, run } = useAction();
  const toast = useToast();
  const reopen = (): Promise<boolean> =>
    run(
      async () => {
        await call(reopenChangeRequest, { params: { id: crId } });
        reload();
      },
      (error) => {
        // another request open on the draft, the draft merged or closed, or anything else: the
        // server's words, and the page as it is now
        if (wayOut(ON_REOPEN_CONFLICT, error) === null) return false;
        toast('error', error.message);
        reload();
        return true;
      },
    );
  return (
    <div className="merge-box">
      <div className="mb-row">
        <span className="mb-ic muted">
          <XCircle size={16} />
        </span>
        <div className="grow">
          <b>Closed without merging</b>
        </div>
        {canReopen ? (
          <button type="button" className="btn sm" disabled={busy} onClick={() => void reopen()}>
            <RotateCcw size={13} /> Reopen
          </button>
        ) : null}
      </div>
    </div>
  );
}
