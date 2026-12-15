/**
 * The audit log, newest first, narrowed by action and by dates, and exported as CSV with the
 * same filters (the export is itself recorded). Each event says who did what to what, from where,
 * and the request id to find it in the server log.
 */
import { useState, type ReactElement } from 'react';
import { Download } from 'lucide-react';
import {
  AuditAction,
  exportAuditEvents,
  listAuditEvents,
  type AuditEvent,
} from '../../../shared/api/admin';
import type { z } from 'zod';
import type { AuditFilter } from '../../../shared/api/admin';
import { usePages } from '../../api/usePages';
import { ErrorState } from '../../components/states';
import { Time } from '../../components/ui';
import { MoreButton } from '../../components/MoreButton';
import { download } from '../../api/call';
import { DownloadButton } from '../../components/DownloadButton';
import { AUDIT_WORDS } from './audit-words';

/** The start of a day picked in a date box, in this browser's time zone; undefined when empty. */
function startOfDay(date: string, daysLater = 0): string | undefined {
  if (!date) return undefined;
  const day = new Date(`${date}T00:00`);
  day.setDate(day.getDate() + daysLater);
  return day.toISOString();
}

/** "role: admin · from: member" */
function detailText(detail: AuditEvent['detail']): string {
  return Object.entries(detail)
    .map(([key, value]) => `${key}: ${String(value)}`)
    .join(' · ');
}

function EventRow({ event }: { event: AuditEvent }): ReactElement {
  const detail = detailText(event.detail);
  return (
    <div className="list-item" style={{ alignItems: 'flex-start' }}>
      <div className="small muted" style={{ width: 120, flex: 'none' }}>
        <Time iso={event.at} />
      </div>
      <div className="grow" style={{ minWidth: 0 }}>
        <div>
          <b>{AUDIT_WORDS[event.action]}</b>
          {event.target ? <span className="muted"> · {event.target.label}</span> : null}
        </div>
        <div className="small muted">
          by {event.actor?.name ?? 'the command line'}
          {event.address ? ` from ${event.address}` : ''}
          {event.requestId ? ` · request ${event.requestId}` : ''}
        </div>
        {detail ? <div className="small mono">{detail}</div> : null}
      </div>
    </div>
  );
}

export function AuditSection(): ReactElement {
  const [action, setAction] = useState<AuditAction | ''>('');
  const [from, setFrom] = useState('');
  const [to, setTo] = useState('');
  // as a query string carries it
  const filter: z.input<typeof AuditFilter> = {
    action: action || undefined,
    since: startOfDay(from),
    // the whole of the last day chosen
    until: startOfDay(to, 1),
  };
  const events = usePages(listAuditEvents, { query: filter });
  return (
    <div>
      <div className="card-b row" style={{ alignItems: 'flex-end', flexWrap: 'wrap' }}>
        <label className="field">
          Action
          <select
            className="select"
            value={action}
            onChange={(e) => setAction(AuditAction.options.find((a) => a === e.target.value) ?? '')}
          >
            <option value="">Any action</option>
            {AuditAction.options.map((a) => (
              <option key={a} value={a}>
                {AUDIT_WORDS[a]}
              </option>
            ))}
          </select>
        </label>
        <label className="field">
          From
          <input
            className="input"
            type="date"
            value={from}
            onChange={(e) => setFrom(e.target.value)}
          />
        </label>
        <label className="field">
          To
          <input className="input" type="date" value={to} onChange={(e) => setTo(e.target.value)} />
        </label>
        <span className="grow" />
        <DownloadButton
          className="btn sm"
          testId="audit-export"
          label="Export as CSV: the audit log, as filtered"
          get={() => download(exportAuditEvents, { query: filter }, 'audit-log.csv')}
        >
          <Download size={13} /> Export as CSV
        </DownloadButton>
      </div>
      {events.error && !events.items ? (
        <div className="card-b">
          <ErrorState error={events.error} onRetry={events.reload} />
        </div>
      ) : null}
      <div className="list" data-testid="audit-log">
        {events.items?.length === 0 ? (
          <div className="list-item small muted">Nothing recorded matches.</div>
        ) : null}
        {events.items?.map((event) => (
          <EventRow key={event.id} event={event} />
        ))}
        <MoreButton more={events.more} busy={events.loadingMore} />
      </div>
    </div>
  );
}
