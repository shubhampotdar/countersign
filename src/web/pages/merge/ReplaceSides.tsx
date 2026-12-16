/**
 * Rows, columns or paragraphs replaced on one side and replaced or edited on the other: each
 * option as the block of lines it writes, next to each other, each a button. There is nothing to
 * type: the engine offers exactly these choices, and each says what it writes (`lines`), whatever
 * its key, so "Keep both rows" shows both in the order they will stand.
 */
import type { ReactElement } from 'react';
import { Check } from 'lucide-react';
import type { MergeConflict } from '../../../engine/browser';
import { firstRowOf, linesOf, RowLines, writtenAt } from './RowLines';

type Option = MergeConflict['options'][number];

function hasLines(option: Option): option is Option & { lines: string[] } {
  return option.lines !== undefined;
}

/**
 * An option that does not say what it writes is not offered: picking it blind could write rows
 * the person never saw. Saying so keeps the missing choice from passing unnoticed.
 */
function unshownWords(unshown: readonly Option[]): string {
  const names = unshown.map((option) => `“${option.label}”`).join(', ');
  return unshown.length === 1
    ? `One more choice, ${names}, is not offered here: this page cannot show what it would write.`
    : `${unshown.length} more choices, ${names}, are not offered here: this page cannot show what they would write.`;
}

export function ReplaceSides({
  conflict,
  choice,
  onChoose,
  heldBy,
}: {
  conflict: MergeConflict;
  choice: string | undefined;
  onChoose: (choice: string) => void;
  /** the id of why nothing can be chosen yet (the conflict is cut short), while it cannot */
  heldBy?: string;
}): ReactElement {
  const replaced = linesOf(conflict.base?.text);
  const shown = conflict.options.filter(hasLines);
  const unshown = conflict.options.filter((option) => !hasLines(option));
  const firstRow = firstRowOf(conflict);
  // only rows that read two ways move an edit: there, the row each choice writes it to is marked
  const moves = conflict.kind === 'row-reading';
  const sides = [linesOf(conflict.main?.text), linesOf(conflict.branch?.text)];
  return (
    <div className="col replace">
      {replaced.length ? (
        <div className="small muted">
          In place of:
          <RowLines lines={replaced} firstRow={firstRow} testId="replaced-rows" />
        </div>
      ) : null}
      <div className="replace-sides">
        {shown.map((option) => {
          const chosen = choice === option.key;
          return (
            <button
              type="button"
              key={option.key}
              className={`replace-side ${chosen ? 'chosen' : ''}`}
              aria-pressed={chosen}
              aria-disabled={heldBy !== undefined || undefined}
              aria-describedby={heldBy}
              onClick={() => onChoose(option.key)}
              data-testid={`option-${option.key}`}
            >
              <span className="bold row replace-label">
                {chosen ? <Check size={14} aria-hidden /> : null}
                {option.label}
              </span>
              {option.lines.length ? (
                <RowLines
                  inButton
                  lines={option.lines}
                  firstRow={firstRow}
                  written={moves ? writtenAt(option.lines, sides) : undefined}
                />
              ) : (
                <span className="small muted">Nothing: this side only deleted them.</span>
              )}
            </button>
          );
        })}
      </div>
      {unshown.length ? (
        <p className="small muted replace-unshown" data-testid="replace-unshown">
          {unshownWords(unshown)}
        </p>
      ) : null}
    </div>
  );
}
