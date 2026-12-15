/**
 * What a change does to the workbook's key outputs: before and after, the move
 * in basis points for rates, the edits that drove each move, and whether the
 * workspace's impact rule needs an extra sign-off.
 */
import { useState, type ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { Gauge, Info, ShieldAlert, ShieldCheck } from 'lucide-react';
import type { DriverRef, OutputImpact } from '../../engine/browser';
import type { ImpactRule } from '../../shared/api/change-requests';
import type { Impact } from '../../shared/api/records';
import { TableScroll } from './TableScroll';
import { XLSX_KINDS, type KindDef } from '../../shared/kinds';

const KIND_BY_KEY = new Map<string, KindDef>(XLSX_KINDS.map((def) => [def.key, def]));

/** Enough drivers to explain most moves; the rest are one click away. */
const DRIVERS_SHOWN = 4;

/** Link to a change in a change request's Changes view (null when the change cannot be placed there). */
export function changeLink(crId: number): (driver: DriverRef) => string | null {
  return (driver) => {
    const { focus } = driver;
    if (!focus) return null;
    const side = focus.side === 'old' ? '&side=old' : '';
    return `/cr/${crId}/changes?sheet=${encodeURIComponent(focus.sheet)}&r=${focus.r}&c=${focus.c}${side}`;
  };
}

function isWholeSheet(driver: DriverRef): boolean {
  return driver.kind === 'sheetsAdded' || driver.kind === 'sheetsRemoved';
}

/** "Cash Flow!B7:DQ7", "Rent Roll · Row 14", or nothing for a whole sheet. */
function driverPlace(driver: DriverRef): string {
  if (isWholeSheet(driver)) return '';
  const structural = driver.kind.startsWith('rows') || driver.kind.startsWith('cols');
  return `${driver.sheet}${structural ? ' · ' : '!'}${driver.range}`;
}

/** One edit that feeds a cell: label, where it is, how many cells, what kind. */
export function DriverChip({
  d: driver,
  to,
  onPick,
  testId,
}: {
  d: DriverRef;
  to?: string | null;
  onPick?: (driver: DriverRef) => void;
  testId: string;
}): ReactElement {
  const def = KIND_BY_KEY.get(driver.kind);
  const kindName = def?.one ?? driver.kind;
  const where = driverPlace(driver);
  const name = isWholeSheet(driver) ? driver.sheet : (driver.label ?? driver.range);
  const body = (
    <>
      <i className={`swatch ${def?.tone ?? 'format'}`} />
      <span className="driver-name">{name}</span>
      {where ? <span className="mono driver-where">{where}</span> : null}
      {driver.count > 1 ? (
        <span className="driver-count">{driver.count.toLocaleString('en-US')} cells</span>
      ) : null}
      <span className="driver-kind">{kindName}</span>
    </>
  );
  const title = `${kindName}: ${name}${where ? ` (${where})` : ''}`;
  if (to) {
    return (
      <Link
        to={to}
        className="driver"
        data-testid={testId}
        data-kind={driver.kind}
        title={`${title}. Open it in the changes`}
      >
        {body}
      </Link>
    );
  }
  if (onPick) {
    return (
      <button
        type="button"
        className="driver"
        data-testid={testId}
        data-kind={driver.kind}
        title={`${title}. Show it in the changes`}
        onClick={() => onPick(driver)}
      >
        {body}
      </button>
    );
  }
  return (
    <span className="driver" data-testid={testId} data-kind={driver.kind} title={title}>
      {body}
    </span>
  );
}

/** Drivers are distinct edits, so kind, sheet and range name each one. */
export function driverKey(driver: DriverRef): string {
  return `${driver.kind}|${driver.sheet}|${driver.range}`;
}

function Drivers({
  drivers,
  linkFor,
  onPick,
}: {
  drivers: DriverRef[];
  linkFor?: (driver: DriverRef) => string | null;
  onPick?: (driver: DriverRef) => void;
}): ReactElement {
  const [showAll, setShowAll] = useState(false);
  if (!drivers.length) {
    return (
      <div className="drivers none small muted" data-testid="output-no-drivers">
        No edit here feeds it through formulas the app can follow (it may depend on a whole-column
        or indirect reference).
      </div>
    );
  }
  const shown = showAll ? drivers : drivers.slice(0, DRIVERS_SHOWN);
  return (
    <div className="drivers" data-testid="output-drivers">
      <span className="drivers-h">Driven by</span>
      {shown.map((driver) => (
        <DriverChip
          key={driverKey(driver)}
          d={driver}
          to={linkFor?.(driver)}
          onPick={onPick}
          testId="output-driver"
        />
      ))}
      {drivers.length > shown.length ? (
        <button
          type="button"
          className="link-btn small"
          onClick={() => setShowAll(true)}
          data-testid="output-drivers-more"
        >
          +{drivers.length - shown.length} more
        </button>
      ) : null}
    </div>
  );
}

/** "Starting point (v3)" reads as "v3" in a narrow column header. */
function shortLabel(label: string): string {
  return label.replace(/^Starting point \((.*)\)$/, '$1');
}

/** Rises and falls are coloured; a "−" (minus sign, not hyphen) marks a fall. */
function deltaClass(row: OutputImpact): string {
  if (!row.changed) return '';
  return row.deltaText.startsWith('−') ? 'down' : 'up';
}

function RuleLine({ rule }: { rule: ImpactRule }): ReactElement {
  if (!rule.triggered.length) {
    return (
      <div className="row muted" data-testid="impact-rule">
        <ShieldCheck size={14} /> No percentage output moves more than {rule.bps} bps, so{' '}
        {rule.approverName}’s sign-off is not required.
      </div>
    );
  }
  return (
    <div className={`row ${rule.satisfied ? '' : 'warn-text'}`} data-testid="impact-rule">
      {rule.satisfied ? <ShieldCheck size={14} /> : <ShieldAlert size={14} />} Moves of more than{' '}
      {rule.bps} bps need approval from <b>{rule.approverName}</b>
      {rule.approverTitle ? ` (${rule.approverTitle})` : ''}:{' '}
      {rule.satisfied ? 'approved.' : 'not yet approved.'}
    </div>
  );
}

/** One key output: its row in the table, then the edits that moved it. */
function OutputRows({
  row,
  rule,
  triggered,
  compact,
  linkFor,
  onPick,
}: {
  row: OutputImpact;
  rule: ImpactRule | null | undefined;
  triggered: boolean;
  compact?: boolean;
  linkFor?: (driver: DriverRef) => string | null;
  onPick?: (driver: DriverRef) => void;
}): ReactElement {
  const place = row.after ?? row.before;
  const rowClass = [
    row.changed ? 'changed' : 'same',
    triggered ? 'flag' : '',
    row.changed && row.drivers ? 'has-drivers' : '',
  ].join(' ');
  return (
    <>
      <tr className={rowClass}>
        <td>
          <div className="bold">{row.label}</div>
          {compact ? null : (
            <div className="tiny muted mono">
              {place?.sheet}!{place?.addr}
            </div>
          )}
        </td>
        <td className="num">{row.before?.text ?? '—'}</td>
        <td className="num bold">{row.after?.text ?? '—'}</td>
        <td className={`num delta ${deltaClass(row)}`}>
          {row.deltaText}
          {rule && triggered ? (
            <span className="tag warn" style={{ marginLeft: 6 }}>
              &gt; {rule.bps} bps
            </span>
          ) : null}
        </td>
      </tr>
      {row.changed && row.drivers ? (
        <tr className={`drivers-row ${triggered ? 'flag' : ''}`} data-output={row.label}>
          <td colSpan={4}>
            <Drivers drivers={row.drivers} linkFor={linkFor} onPick={onPick} />
          </td>
        </tr>
      ) : null}
    </>
  );
}

/** "What this does to the outputs": key outputs before and after, the change in bps for rates, and the edits behind each move. */
export function ImpactPanel({
  impact,
  rule,
  title = 'What this does to the outputs',
  compact,
  testId = 'impact-panel',
  linkFor,
  onPick,
}: {
  impact: Impact | null;
  rule?: ImpactRule | null;
  title?: string;
  compact?: boolean;
  testId?: string;
  /** where a driver links to (the change in the Changes view) */
  linkFor?: (driver: DriverRef) => string | null;
  /** alternatively, show the driver on the same page */
  onPick?: (driver: DriverRef) => void;
}): ReactElement | null {
  if (!impact) return null;
  const triggered = new Set((rule?.triggered ?? []).map((t) => t.id));
  const anyChange = impact.rows.some((r) => r.changed);
  const showFoot = Boolean(impact.note) || !anyChange || Boolean(rule?.applies);
  return (
    <div className="card impact" data-testid={testId}>
      <div className="card-h">
        <Gauge size={16} />
        <h3 className="grow">{title}</h3>
        <span className="small muted">
          {impact.from} → {impact.to}
        </span>
      </div>
      <TableScroll label="Key outputs">
        <table className="impact-table">
          <thead>
            <tr>
              <th>Key output</th>
              <th className="num">{shortLabel(impact.from)}</th>
              <th className="num">{shortLabel(impact.to)}</th>
              <th className="num">Change</th>
            </tr>
          </thead>
          <tbody>
            {impact.rows.map((row) => (
              <OutputRows
                key={row.id}
                row={row}
                rule={rule}
                triggered={triggered.has(row.id)}
                compact={compact}
                linkFor={linkFor}
                onPick={onPick}
              />
            ))}
          </tbody>
        </table>
      </TableScroll>
      {showFoot ? (
        <div className="impact-foot small">
          {impact.note ? (
            <div className="row muted" style={{ alignItems: 'flex-start' }}>
              <Info size={14} style={{ flex: 'none', marginTop: 2 }} /> {impact.note}
            </div>
          ) : null}
          {anyChange ? null : <div className="muted">None of the key outputs move.</div>}
          {rule?.applies ? <RuleLine rule={rule} /> : null}
        </div>
      ) : null}
    </div>
  );
}
