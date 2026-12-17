/**
 * What moved the selected cell, or which key outputs it feeds, under its before and after. When
 * the engine cut the trace short, its reason is shown, so an untraced cell never reads as one
 * that nothing feeds.
 */
import type { ReactElement } from 'react';
import type { DriverRef } from '../../../engine/browser';
import { DriverChip, driverKey } from '../Impact';
import type { CellTrace } from './trace';

/** Under a list the server cut short: how much of it is shown. */
function FirstOf({ shown, count }: { shown: number; count?: number }): ReactElement | null {
  if (count === undefined || count <= shown) return null;
  return (
    <div className="tiny muted" data-testid="trace-first-of">
      The first {shown} of {count}.
    </div>
  );
}

function MovedBy({
  drivers,
  count,
  traced,
  onDriver,
}: {
  drivers: DriverRef[];
  count?: number;
  traced: boolean;
  onDriver: (driver: DriverRef) => void;
}): ReactElement | null {
  if (drivers.length) {
    return (
      <div className="trace-box" data-testid="cell-drivers">
        <div className="tiny muted bold">MOVED BY</div>
        {drivers.map((driver) => (
          <DriverChip key={driverKey(driver)} d={driver} onPick={onDriver} testId="cell-driver" />
        ))}
        <FirstOf shown={drivers.length} count={count} />
      </div>
    );
  }
  if (!traced) return null;
  return (
    <div className="small muted" data-testid="cell-drivers-none">
      No edit here feeds this cell through formulas the app can follow.
    </div>
  );
}

function Feeds({
  labels,
  count,
  traced,
}: {
  labels: string[];
  count?: number;
  traced: boolean;
}): ReactElement | null {
  if (labels.length) {
    return (
      <div className="trace-box" data-testid="cell-feeds">
        <div className="tiny muted bold">FEEDS KEY OUTPUTS</div>
        <div className="small">{labels.join(' · ')}</div>
        <FirstOf shown={labels.length} count={count} />
      </div>
    );
  }
  if (!traced) return null;
  return (
    <div className="small muted" data-testid="cell-feeds-none">
      Feeds none of the key outputs.
    </div>
  );
}

export function TraceDetails({
  trace,
  onDriver,
}: {
  trace: CellTrace | null;
  onDriver: (driver: DriverRef) => void;
}): ReactElement | null {
  if (!trace) return null;
  if (trace.following) {
    return (
      <output className="small muted" data-testid="trace-following">
        Following the formulas…
      </output>
    );
  }
  // with a notice, "none" would claim more than the engine found out
  const traced = !trace.notice;
  return (
    <>
      {trace.movedBy ? (
        <MovedBy
          drivers={trace.movedBy}
          count={trace.movedByCount}
          traced={traced}
          onDriver={onDriver}
        />
      ) : null}
      {trace.feeds ? <Feeds labels={trace.feeds} count={trace.feedsCount} traced={traced} /> : null}
      {trace.notice ? (
        <div className="small muted" data-testid="trace-notice">
          {trace.notice}
        </div>
      ) : null}
    </>
  );
}
