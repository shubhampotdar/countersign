/**
 * The merge box at the end of the conversation: for an open request, each
 * condition for merging (reviews, checks, the impact rule, conflicts with
 * Main) and the Merge button; for a merged one, the result and its
 * self-check; for a closed one, Reopen.
 */
import type { ReactElement } from 'react';
import { RotateCcw, XCircle } from 'lucide-react';
import { Link } from 'react-router-dom';
import {
  reopenChangeRequest,
  type ChangeRequestPageData,
} from '../../../../shared/api/change-requests';
import { can } from '../../../access';
import { call } from '../../../api/call';
import { wayOut, type ConflictPlan } from '../../../api/conflicts';
import { useAction } from '../../../api/hooks';
import { takeLostFocus } from '../../../components/focus-landing';
import { useRefusedHere } from '../../../components/useRefusedHere';
import { MergedBox } from './MergedBox';
import { OpenMergeBox } from './OpenMergeBox';
import { BusyButton } from '../../../components/BusyButton';

export function MergeBox({
  data,
  reload,
  askAgain,
}: {
  data: ChangeRequestPageData;
  reload: () => void;
  /** load again, asking the server to try work that stopped now; a plain reload when absent */
  askAgain?: () => void;
}): ReactElement {
  if (data.cr.status === 'merged') return <MergedBox data={data} />;
  if (data.cr.status === 'closed') {
    return (
      <ClosedBox
        crId={data.cr.id}
        canReopen={can(data.access, 'contribute')}
        refused={data.access.refusals.reopen ?? null}
        openRequestId={data.openRequestId}
        reload={reload}
      />
    );
  }
  return <OpenMergeBox data={data} reload={reload} askAgain={askAgain} />;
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
  changed_since_shown: 'load-again',
  in_progress: 'load-again',
  other: 'load-again',
};

function ClosedBox({
  crId,
  canReopen,
  refused,
  openRequestId,
  reload,
}: {
  crId: number;
  canReopen: boolean;
  /** why it cannot be reopened now (another request open on its draft), in the server's words */
  refused: string | null;
  /** that other request */
  openRequestId: number | null;
  reload: () => void;
}): ReactElement {
  const { busy, failed, run } = useAction();
  // the refusal stays beside Reopen, which is held while pressing it would be refused again
  const refusedHere = useRefusedHere(String(canReopen), 'reopen-refused-here');
  const reopen = (): Promise<boolean> => {
    refusedHere.clear();
    return run(
      async () => {
        await call(reopenChangeRequest, { params: { id: crId } });
        reload();
      },
      (error) => {
        // another request open on the draft, the draft merged or closed, or anything else: the
        // server's words, and the page as it is now
        if (wayOut(ON_REOPEN_CONFLICT, error) === null) return false;
        refusedHere.say(error);
        reload();
        return true;
      },
    );
  };
  return (
    <div className="merge-box">
      <div className="mb-row">
        <span className="mb-ic muted">
          <XCircle size={16} />
        </span>
        <div className="grow">
          <b>Closed without merging</b>
        </div>
        {canReopen && !refused ? (
          <BusyButton
            type="button"
            className="btn sm"
            busy={busy}
            failed={failed}
            disabled={refusedHere.holds}
            onClick={() => void reopen()}
          >
            <RotateCcw size={13} /> Reopen
          </BusyButton>
        ) : null}
      </div>
      {refused ? null : refusedHere.banner}
      {canReopen && refused ? (
        // where focus lands when a refused Reopen took its button away
        <div
          className="mb-row small muted"
          data-testid="reopen-refused"
          tabIndex={-1}
          ref={takeLostFocus}
        >
          <span className="grow">
            {refused}
            {openRequestId === null ? null : (
              <>
                {' '}
                <Link to={`/cr/${openRequestId}`}>Go to the open change request</Link>
              </>
            )}
          </span>
        </div>
      ) : null}
    </div>
  );
}
