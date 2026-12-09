/** Changes of kinds without their own view yet, one generic row each: kind, item, before, after. */
import type { ReactElement } from 'react';
import { kindName, type OtherChange } from './other-changes';

function Value({ text, side }: { text: string | null; side: 'before' | 'after' }): ReactElement {
  if (text === null) {
    return <span className="muted">{side === 'before' ? '(not there)' : '(removed)'}</span>;
  }
  return <span className={`other-value ${side}`}>{text}</span>;
}

function OtherChangeRow({ change }: { change: OtherChange }): ReactElement {
  // an item the engine names without a value (a validation rule moved, say) is its label alone
  const hasValues = change.before !== null || change.after !== null;
  return (
    <div className="list-item other-change" data-testid="other-change" data-kind={change.kind}>
      <span className="tag">{kindName(change.kind)}</span>
      <div className="grow" style={{ minWidth: 0 }}>
        <div className="bold">{change.label}</div>
        {hasValues ? (
          <div className="small mt-sm row" style={{ flexWrap: 'wrap', gap: 6 }}>
            <span className="sr-only">Before:</span>
            <Value text={change.before} side="before" />
            <span className="muted" aria-hidden>
              →
            </span>
            <span className="sr-only">After:</span>
            <Value text={change.after} side="after" />
          </div>
        ) : null}
      </div>
    </div>
  );
}

/** Nothing at all when there are none, so diffs of today's kinds look as they always have. */
export function OtherChanges({ changes }: { changes: OtherChange[] }): ReactElement | null {
  if (changes.length === 0) return null;
  return (
    <div className="card" data-testid="other-changes">
      <div className="card-h">
        <h3 className="grow">Other changes</h3>
        <span className="small muted">
          {changes.length} {changes.length === 1 ? 'change' : 'changes'} shown in a simple form
        </span>
      </div>
      <div className="list">
        {changes.map((change) => (
          <OtherChangeRow key={change.id} change={change} />
        ))}
      </div>
    </div>
  );
}
