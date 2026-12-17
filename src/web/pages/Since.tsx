/** "What changed since the IC version": a locked version compared with current Main. */
import { useState, type ReactElement } from 'react';
import { KnownPeople } from '../people';
import { Link, useParams } from 'react-router-dom';
import { ArrowLeft, GitMerge, Lock } from 'lucide-react';
import type { DriverRef, OutputImpact, OutputReading, Pos } from '../../engine/browser';
import type { KeyOutputPlacement } from '../../shared/api/change-requests';
import { getFile } from '../../shared/api/files';
import { changesSince, type MergedSince } from '../../shared/api/versions';
import { T } from '../../shared/glossary';
import { useApi } from '../api/hooks';
import { useRowKeyChoice } from '../components/xlsx-diff/useRowKeyChoice';
import { ComparisonView } from '../components/ComparisonView';
import { ImpactPanel } from '../components/Impact';
import { KindChips } from '../components/Kinds';
import { Person, Time } from '../components/ui';
import { PageState, ReloadFailed } from '../components/states';
import type { Place } from '../components/xlsx-diff/items';
import { useCrumbs } from '../crumbs';
import { plural } from '../format';

/** The width of the key outputs panel beside the list of merged requests. */

function positionOf(reading: OutputReading | null): Pos | null {
  return reading ? { sheet: reading.sheet, r: reading.r, c: reading.c } : null;
}

/** Where each key output is in the two versions, so the cell details can name the outputs a cell feeds. */
function placements(rows: OutputImpact[]): KeyOutputPlacement[] {
  return rows.map((row) => ({
    id: row.id,
    label: row.label,
    before: positionOf(row.before),
    after: positionOf(row.after),
  }));
}

export function SincePage(): ReactElement {
  const { id, vid } = useParams();
  const { data: file } = useApi(getFile, id ? { params: { id } } : null);
  const { data, error, reload } = useApi(changesSince, id && vid ? { params: { id, vid } } : null);
  const pickRowKey = useRowKeyChoice(file?.file.id, file?.access, reload);
  const [focus, setFocus] = useState<Place | null>(null);
  const name = data ? (data.from.tag ?? `version ${data.from.number}`) : '';
  useCrumbs(
    file && data
      ? [
          { label: file.workspace.name, to: `/w/${file.workspace.id}` },
          { label: file.file.name, to: `/f/${id}` },
          { label: `Since ${name}` },
        ]
      : null,
  );
  if (!data || !file) return <PageState error={error} onRetry={reload} label="Comparing…" />;
  const { from, impact } = data;
  const pickDriver = (driver: DriverRef): void => {
    if (!driver.focus) return;
    setFocus(driver.focus);
    // the grid is further down the page, below the outputs and the merged requests
    document
      .querySelector('[data-testid="diff-grid"]')
      ?.scrollIntoView({ behavior: 'smooth', block: 'center' });
  };
  return (
    // the people this page's answer names, for every name shown on it
    <KnownPeople users={data.users}>
      <div className="page wide">
        <ReloadFailed error={error} onRetry={reload} />
        <div className="ph" style={{ marginBottom: 12 }}>
          <div className="grow">
            <h1 data-testid="since-title">
              What changed since{' '}
              <span className="lock-tag" style={{ fontSize: 16, verticalAlign: 3 }}>
                <Lock size={13} /> {name}
              </span>
            </h1>
            <div className="sub">
              <Link to={`/f/${id}`}>
                <ArrowLeft size={13} /> {file.file.name}
              </Link>
              ·
              <span>
                {T.main} version {from.number}
                {from.lockedAt && from.lockedBy ? (
                  <>
                    {' '}
                    (locked <Time iso={from.lockedAt} /> by{' '}
                    <Person id={from.lockedBy} withAvatar={false} />)
                  </>
                ) : null}{' '}
                compared with {T.main} now (version {data.to.number})
              </span>
              ·<b>{data.diff.summary}</b>
            </div>
            <div className="cr-kinds">
              <KindChips kind={file.file.kind} counts={data.diff.counts} testId="since-kinds" />
            </div>
          </div>
        </div>
        {/* the columns come from the style sheet, which stacks them on a tablet */}
        <div className={`grid-2 mb ${impact ? 'since-columns' : 'one-column'}`}>
          {impact ? (
            <ImpactPanel impact={impact} title={`Key outputs since ${name}`} onPick={pickDriver} />
          ) : null}
          <MergedSinceCard requests={data.crs} name={name} />
        </div>
        <ComparisonView
          diff={data.diff}
          before={data.before}
          after={data.after}
          initialFocus={focus}
          outputs={placements(impact?.rows ?? [])}
          versions={{ before: data.from.id, after: data.to.id }}
          onPickRowKey={pickRowKey}
        />
      </div>
    </KnownPeople>
  );
}

function MergedSinceCard({
  requests,
  name,
}: {
  requests: MergedSince[];
  name: string;
}): ReactElement {
  return (
    <div className="card" data-testid="since-crs">
      <div className="card-h">
        <GitMerge size={16} />
        <h3 className="grow">{plural(requests.length, 'change request')} merged since</h3>
      </div>
      <div className="list">
        {requests.length === 0 ? (
          <div className="empty small">Nothing has been merged since {name}.</div>
        ) : null}
        {requests.map((request) => (
          <div key={request.id} className="list-item" style={{ alignItems: 'flex-start' }}>
            <span className="tag merged">v{request.versionNumber}</span>
            <div className="grow small">
              <Link to={`/cr/${request.id}`} className="bold">
                #{request.number} {request.title}
              </Link>
              <div className="muted mt-sm">
                by <Person id={request.authorId} withAvatar={false} />, merged{' '}
                <Time iso={request.mergedAt} /> by{' '}
                <Person id={request.mergedBy} withAvatar={false} />
              </div>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}
