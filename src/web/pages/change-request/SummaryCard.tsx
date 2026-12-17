/** The "What changed" card of a change request: the summary line and a few counts. */
import { useEffect, useRef, type ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { ArrowRight, FileDiff } from 'lucide-react';
import type { ChangeRequestPageData } from '../../../shared/api/change-requests';
import { T } from '../../../shared/glossary';
import { NOT_KNOWN, shownCount } from '../../format';
import { isWorkbookCounts } from './counts';

interface Stat {
  value: string;
  label: string;
  swatch: string;
}

/** "+3 / −1": the engine's rows and columns inserted or added at the end, and deleted. */
function axisChanges(inserted: number | undefined, deleted: number | undefined): string {
  if (inserted === undefined || deleted === undefined) return NOT_KNOWN;
  const added = inserted > 0 ? `+${shownCount(inserted)}` : '0';
  const removed = deleted > 0 ? ` / −${shownCount(deleted)}` : '';
  return `${added}${removed}`;
}

/** "+30 / −12": words added and removed, as the engine counted them. */
function wordChanges(added: number | undefined, removed: number | undefined): string {
  if (added === undefined || removed === undefined) return NOT_KNOWN;
  return `+${shownCount(added)} / −${shownCount(removed)}`;
}

function summaryStats(counts: NonNullable<ChangeRequestPageData['counts']>): Stat[] {
  if (isWorkbookCounts(counts)) {
    return [
      { value: shownCount(counts.input), label: T.input, swatch: 'input' },
      { value: shownCount(counts.formula), label: T.formula, swatch: 'formula' },
      { value: shownCount(counts.recalc), label: T.recalc, swatch: 'recalc' },
      {
        value: axisChanges(counts.linesInserted, counts.linesDeleted),
        label: 'Rows / columns',
        swatch: 'ins',
      },
    ];
  }
  return [
    { value: shownCount(counts.modified), label: 'Paragraphs changed', swatch: 'input' },
    { value: shownCount(counts.inserted), label: 'Paragraphs added', swatch: 'ins' },
    { value: shownCount(counts.deleted), label: 'Paragraphs removed', swatch: 'del' },
    {
      value: wordChanges(counts.wordsAdded, counts.wordsRemoved),
      label: 'Words',
      swatch: 'recalc',
    },
  ];
}

export function SummaryCard({
  data,
  focusOn = null,
}: {
  data: ChangeRequestPageData;
  /** a newer version asked for with "Show it": once it is the one summed up, the card takes the focus */
  focusOn?: number | null;
}): ReactElement {
  const { cr } = data;
  const card = useRef<HTMLElement>(null);
  const headId = data.head.id;
  useEffect(() => {
    if (focusOn !== null && headId === focusOn) card.current?.focus();
  }, [focusOn, headId]);
  const mainMovedNote =
    data.merge.mainMoved && cr.status === 'open'
      ? `. ${T.main} is now at version ${data.main.number}.`
      : '.';
  return (
    <section
      className="card"
      data-testid="summary-card"
      ref={card}
      tabIndex={-1}
      aria-label={`What changed in version ${data.head.number}`}
    >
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
    </section>
  );
}
