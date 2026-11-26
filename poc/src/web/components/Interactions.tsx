import { Workflow } from 'lucide-react';

const side = (s: string) => (s === 'main' ? 'Main' : 'the draft');
const where = (x: any) => `${x.sheet}!${x.addr}${x.label ? ` (${x.label})` : ''}`;

/** Non-blocking: changes that do not overlap but interact through formulas. */
export function InteractionNotice({ data, compact }: { data: { pairs: any[]; sharedOutputs: string[] } | null; compact?: boolean }) {
  if (!data) return null;
  return (
    <div className={compact ? 'grow' : 'notice mb'} data-testid="interactions">
      {!compact && <Workflow size={16} style={{ flex: 'none', marginTop: 1 }} />}
      <div>
        <b>These changes interact.</b> They do not touch the same cells, but they meet in the formulas, so the merged numbers are ones neither side has seen on its own.
        <ul style={{ margin: '6px 0 0', paddingLeft: 18 }}>
          {data.sharedOutputs.length > 0 && <li>Both sides’ changes feed <b>{data.sharedOutputs.join(', ')}</b>.</li>}
          {data.pairs.slice(0, 5).map((p, i) => <li key={i}>{side(p.from.side)}’s change to {where(p.from)} feeds {side(p.to.side)}’s change to {where(p.to)}.</li>)}
          {data.pairs.length > 5 && <li>…and {data.pairs.length - 5} more.</li>}
        </ul>
      </div>
    </div>
  );
}
