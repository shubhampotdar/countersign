/**
 * What moved the selected cell, or which key outputs it feeds, under its before and after. When
 * the engine cut the trace short, its reason is shown, so an untraced cell never reads as one
 * that nothing feeds.
 */
import type { ReactElement } from 'react';
import type { DriverRef } from '../../../engine/browser';
import { DriverChip, driverKey } from '../Impact';
import type { CellTrace } from './trace';

function MovedBy({
  drivers,
  traced,
  onDriver,
}: {
  drivers: DriverRef[];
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

function Feeds({ labels, traced }: { labels: string[]; traced: boolean }): ReactElement | null {
  if (labels.length) {
    return (
      <div className="trace-box" data-testid="cell-feeds">
        <div className="tiny muted bold">FEEDS KEY OUTPUTS</div>
        <div className="small">{labels.join(' · ')}</div>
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
  // with a notice, "none" would claim more than the engine found out
  const traced = !trace.notice;
  return (
    <>
      {trace.movedBy ? (
        <MovedBy drivers={trace.movedBy} traced={traced} onDriver={onDriver} />
      ) : null}
      {trace.feeds ? <Feeds labels={trace.feeds} traced={traced} /> : null}
      {trace.notice ? (
        <div className="small muted" data-testid="trace-notice">
          {trace.notice}
        </div>
      ) : null}
    </>
  );
}
