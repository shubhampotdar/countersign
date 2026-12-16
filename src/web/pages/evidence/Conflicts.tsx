/**
 * Each conflict the merge decided, with its decision. A conflict whose values were cut short says
 * so, and is fetched whole on asking (`GET /change-requests/:id/conflicts/:conflictId`).
 */
import { useState, type ReactElement } from 'react';
import { getConflict } from '../../../shared/api/change-requests';
import type { EvidenceConflict, EvidencePack } from '../../../shared/api/evidence';
import { call } from '../../api/call';
import { toApiError } from '../../api/client';
import { BusyButton } from '../../components/BusyButton';
import { TableScroll } from '../../components/TableScroll';
import { resolutionText } from '../../components/timeline/resolutions';
import { evidenceConflictTitle } from '../merge/conflict-kinds';
import { CutMark, CutNote } from './cut';
import type { ChangeRequestFacts } from './parts';

/** One decided conflict as a row; cut short, with the way to see it whole. */
function ConflictRow({
  conflict: shown,
  requestId,
}: {
  conflict: EvidenceConflict;
  requestId: string;
}): ReactElement {
  const [whole, setWhole] = useState<EvidenceConflict | null>(null);
  const [asking, setAsking] = useState(false);
  const [failed, setFailed] = useState<string | null>(null);
  const conflict = whole ?? shown;
  const { id } = shown;
  const showWhole = (conflictId: string): void => {
    setAsking(true);
    setFailed(null);
    call(getConflict, { params: { id: requestId, conflictId } })
      .then((detail) => {
        if (detail.state === 'merged') setWhole(detail.decision);
        else setFailed('This request is not merged, so it has no decision to show whole.');
      })
      .catch((e: unknown) => setFailed(toApiError(e).message))
      .finally(() => setAsking(false));
  };
  return (
    <tr>
      <td>
        {/* an item's location is its key, which is for the engine; its label names it */}
        {conflict.kind === 'item' ? (conflict.label ?? '') : conflict.location}
        {conflict.label && conflict.kind !== 'item' ? (
          <div className="tiny muted">{conflict.label}</div>
        ) : null}
        {whole ? null : <CutMark clipped={shown.clipped} />}
        {shown.clipped && !whole && id ? (
          <BusyButton
            type="button"
            className="btn sm no-print"
            busy={asking}
            failed={failed !== null}
            onClick={() => showWhole(id)}
            data-testid="evidence-show-whole"
          >
            {asking ? 'Fetching it whole…' : 'Show it whole'}
          </BusyButton>
        ) : null}
        {failed ? (
          <div className="field-error" role="alert">
            {failed}
          </div>
        ) : null}
      </td>
      <td>
        <b>{evidenceConflictTitle(conflict)}</b>
        <div>{conflict.problem}</div>
      </td>
      <td>{conflict.startingPoint}</td>
      <td>{conflict.main}</td>
      <td>{conflict.draft}</td>
      <td>
        <b>{resolutionText(conflict.decision)}</b>
        <div className="tiny muted">by {conflict.decidedBy?.name}</div>
      </td>
    </tr>
  );
}

export function Conflicts({
  conflicts,
  status,
  cut,
  requestId,
}: {
  conflicts: EvidencePack['conflicts'];
  status: ChangeRequestFacts['status'];
  cut: EvidencePack['cut'];
  requestId: string;
}): ReactElement {
  if (conflicts.length === 0) {
    return (
      <p className="ev-p muted">
        {status === 'merged' ? 'No conflicts: nothing needed a decision.' : 'Not merged yet.'}
      </p>
    );
  }
  return (
    <>
      <TableScroll label="Conflicts decided">
        <table className="ev-table" data-testid="evidence-conflicts">
          <thead>
            <tr>
              <th>Where</th>
              <th>Problem</th>
              <th>Starting point</th>
              <th>Main</th>
              <th>Draft</th>
              <th>Decision</th>
            </tr>
          </thead>
          <tbody>
            {conflicts.map((conflict) => (
              <ConflictRow
                key={conflict.id ?? `${conflict.location}|${conflict.problem}`}
                conflict={conflict}
                requestId={requestId}
              />
            ))}
          </tbody>
        </table>
      </TableScroll>
      <CutNote cut={cut} path="conflicts" shown={conflicts.length} />
    </>
  );
}
