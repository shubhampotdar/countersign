/** The "What changed" card of a change request: the summary line and a few counts. */
import type { ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { ArrowRight, FileDiff } from 'lucide-react';
import type { ChangeRequestPageData } from '../../../shared/api/change-requests';
import { T } from '../../../shared/glossary';
import { isWorkbookCounts } from './counts';

interface Stat {
  value: number | string;
  label: string;
  swatch: string;
}

/** "+3 / −1": rows and columns inserted and deleted, together. */
function axisChanges(inserted: number, deleted: number): string {
  const added = inserted > 0 ? `+${inserted}` : '0';
  const removed = deleted > 0 ? ` / −${deleted}` : '';
  return `${added}${removed}`;
}

function summaryStats(counts: NonNullable<ChangeRequestPageData['counts']>): Stat[] {
  if (isWorkbookCounts(counts)) {
    return [
      { value: counts.input, label: T.input, swatch: 'input' },
      { value: counts.formula, label: T.formula, swatch: 'formula' },
      { value: counts.recalc, label: T.recalc, swatch: 'recalc' },
      {
        value: axisChanges(
          counts.rowsInserted + counts.colsInserted,
          counts.rowsDeleted + counts.colsDeleted,
        ),
        label: 'Rows / columns',
        swatch: 'ins',
      },
    ];
  }
  return [
    { value: counts.modified, label: 'Paragraphs changed', swatch: 'input' },
    { value: counts.inserted, label: 'Paragraphs added', swatch: 'ins' },
    { value: counts.deleted, label: 'Paragraphs removed', swatch: 'del' },
    { value: `+${counts.wordsAdded} / −${counts.wordsRemoved}`, label: 'Words', swatch: 'recalc' },
  ];
}

export function SummaryCard({ data }: { data: ChangeRequestPageData }): ReactElement {
  const { cr } = data;
  const mainMovedNote =
    data.merge.mainMoved && cr.status === 'open'
      ? `. ${T.main} is now at version ${data.main.number}.`
      : '.';
  return (
    <div className="card" data-testid="summary-card">
      <div className="card-h">
        <FileDiff size={16} />
        <h3 className="grow">What changed</h3>
        <Link className="btn sm primary" to={`/cr/${cr.id}/changes`}>
          Review changes <ArrowRight size={13} />
        </Link>
      </div>
      <div className="card-b col">
        <div className="bold" data-testid="summary-text">
          {data.summary}
        </div>
        {/* the draft could not be compared: the summary says why, and there is nothing to count */}
        {data.counts ? (
          <div className="stat-grid">
            {summaryStats(data.counts).map((stat) => (
              <div key={stat.label} className="stat">
                <div className="n">{stat.value}</div>
                <div className="l">
                  <i className={`swatch ${stat.swatch}`} aria-hidden />
                  {stat.label}
                </div>
              </div>
            ))}
          </div>
        ) : null}
        <div className="small muted">
          Compared with {T.main} version {data.base.number} (the {T.startingPoint} of the draft)
          {mainMovedNote}
        </div>
      </div>
    </div>
  );
}
