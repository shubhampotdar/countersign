/**
 * Both sides replaced the same rows, columns or paragraphs with different ones: the two versions
 * as blocks of lines next to each other, each a button. One side's lines stay, never both, and
 * there is nothing to type: the engine offers exactly these choices.
 */
import type { ReactElement } from 'react';
import { Check } from 'lucide-react';
import type { MergeConflict } from '../../../engine/browser';

function linesOf(text: string | undefined): string[] {
  return text ? text.split('\n') : [];
}

/** Lines with a key each: the same line may appear twice, and lines never reorder, so its place is its identity. */
function keyed(lines: readonly string[]): { line: string; key: string }[] {
  return lines.map((line, place) => ({ line, key: `${place}:${line}` }));
}

export function ReplaceSides({
  conflict,
  choice,
  onChoose,
}: {
  conflict: MergeConflict;
  choice: string | undefined;
  onChoose: (choice: string) => void;
}): ReactElement {
  const replaced = linesOf(conflict.base?.text);
  return (
    <div className="col" style={{ gap: 8 }}>
      {replaced.length ? (
        <div className="small muted">
          In place of: <span className="mono">{replaced.join(' · ')}</span>
        </div>
      ) : null}
      <div className="replace-sides">
        {conflict.options.map((option) => {
          const side =
            option.key === 'main' || option.key === 'branch' ? conflict[option.key] : undefined;
          const lines = linesOf(side?.text);
          const chosen = choice === option.key;
          return (
            <button
              type="button"
              key={option.key}
              className={`replace-side ${chosen ? 'chosen' : ''}`}
              aria-pressed={chosen}
              onClick={() => onChoose(option.key)}
              data-testid={`option-${option.key}`}
            >
              <span className="bold row" style={{ gap: 6 }}>
                {chosen ? <Check size={14} aria-hidden /> : null}
                {option.label}
              </span>
              {lines.length ? (
                <ul className="replace-lines mono small">
                  {keyed(lines).map(({ line, key }) => (
                    <li key={key}>{line}</li>
                  ))}
                </ul>
              ) : (
                <span className="small muted">Nothing: this side only deleted them.</span>
              )}
            </button>
          );
        })}
      </div>
    </div>
  );
}
