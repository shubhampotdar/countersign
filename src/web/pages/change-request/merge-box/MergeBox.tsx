/**
 * The merge box at the end of the conversation: for an open request, each
 * condition for merging (reviews, checks, the impact rule, conflicts with
 * Main) and the Merge button; for a merged one, the result and its
 * self-check; for a closed one, Reopen.
 */
import type { ReactElement } from 'react';
import { RotateCcw, XCircle } from 'lucide-react';
import type { ChangeRequestPageData } from '../../../../shared/api/change-requests';
import { request } from '../../../api/client';
import { useAction } from '../../../api/hooks';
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
  if (data.cr.status === 'closed') return <ClosedBox crId={data.cr.id} reload={reload} />;
  return <OpenMergeBox data={data} reload={reload} />;
}

function ClosedBox({ crId, reload }: { crId: number; reload: () => void }): ReactElement {
  const { busy, run } = useAction();
  const reopen = (): Promise<boolean> =>
    run(async () => {
      await request(`/change-requests/${crId}/reopen`, { method: 'POST' });
      reload();
    });
  return (
    <div className="merge-box">
      <div className="mb-row">
        <span className="mb-ic muted">
          <XCircle size={16} />
        </span>
        <div className="grow">
          <b>Closed without merging</b>
        </div>
        <button type="button" className="btn sm" disabled={busy} onClick={() => void reopen()}>
          <RotateCcw size={13} /> Reopen
        </button>
      </div>
    </div>
  );
}
