/** The notice that two sides' changes meet in the formulas even though they touch different cells. */
import type { ReactElement } from 'react';
import { Workflow } from 'lucide-react';
import type { Interaction } from '../../engine/browser';
import type { Interactions } from '../../shared/api/change-requests';

/** One end of an interaction: a cell one side changed. */
type InteractionEnd = Interaction['from'];

/** A long list would bury the point; the count of the rest is enough. */
const MAX_PAIRS_LISTED = 5;

function sideName(side: InteractionEnd['side']): string {
  return side === 'main' ? 'Main' : 'the draft';
}

function cellName(end: InteractionEnd): string {
  const label = end.label ? ` (${end.label})` : '';
  return `${end.sheet}!${end.addr}${label}`;
}

function pairKey({ from, to }: { from: InteractionEnd; to: InteractionEnd }): string {
  return `${from.side}:${from.sheet}!${from.addr}>${to.side}:${to.sheet}!${to.addr}`;
}

/** Non-blocking: changes that do not overlap but interact through formulas. */
export function InteractionNotice({
  data,
  compact,
}: {
  data: Interactions | null;
  compact?: boolean;
}): ReactElement | null {
  if (!data) return null;
  const hidden = data.pairs.length - MAX_PAIRS_LISTED;
  return (
    <div className={compact ? 'grow' : 'notice mb'} data-testid="interactions">
      {compact ? null : <Workflow size={16} style={{ flex: 'none', marginTop: 1 }} />}
      <div>
        <b>These changes interact.</b> They do not touch the same cells, but they meet in the
        formulas, so the merged numbers are ones neither side has seen on its own.
        <ul style={{ margin: '6px 0 0', paddingLeft: 18 }}>
          {data.sharedOutputs.length > 0 ? (
            <li>
              Both sides’ changes feed <b>{data.sharedOutputs.join(', ')}</b>.
            </li>
          ) : null}
          {data.pairs.slice(0, MAX_PAIRS_LISTED).map((p) => (
            <li key={pairKey(p)}>
              {sideName(p.from.side)}’s change to {cellName(p.from)} feeds {sideName(p.to.side)}’s
              change to {cellName(p.to)}.
            </li>
          ))}
          {hidden > 0 ? <li>…and {hidden} more.</li> : null}
        </ul>
      </div>
    </div>
  );
}
