/**
 * Rows (or paragraphs) a conflict shows as lines: one a line, never run together, each with its
 * row number: the engine's own ("Row 3: …", in that side's rows) where it gives one, else counted
 * from where the conflict says its rows start. A line a choice writes that is on
 * neither side as it stands (the other side's edit, moved to where this choice puts it) is marked,
 * so the row the decision writes is said, not left to be worked out. Inside a choice's button the
 * lines are spans shown as lines (a button holds words only, never a list), and every space sits
 * outside the inner spans, so the name a screen reader reads is "Row 2: 7 · 14 Row 3: …", never
 * "Row 2:7 · 14".
 */
import { Fragment, type ReactElement } from 'react';

/** The first row a row conflict's lines stand at ("Rows 2–6 (at the starting point)"); else null. */
export function firstRowOf(conflict: { kind: string; location: string }): number | null {
  if (!conflict.kind.startsWith('row')) return null;
  const found = /^rows? (\d+)/i.exec(conflict.location);
  return found ? Number(found[1]) : null;
}

/** A conflict side's text as its lines. */
export function linesOf(text: string | undefined): string[] {
  return text ? text.split('\n') : [];
}

/** A line the engine numbered itself ("Row 3: 2 · 4", in the side's own rows). */
const NUMBERED = /^Row (\d+): /;

/** A line as its row number, if the engine gave one, and its text without it. */
function readLine(line: string): { row: number | null; text: string } {
  const found = NUMBERED.exec(line);
  return found
    ? { row: Number(found[1]), text: line.slice(found[0].length) }
    : { row: null, text: line };
}

/**
 * The places among `lines` that neither side holds there now: where a choice writes something of
 * its own (an edit moved with its record). None for a choice that is one side's lines as they are.
 */
export function writtenAt(
  lines: readonly string[],
  sides: readonly (readonly string[])[],
): ReadonlySet<number> {
  return new Set(
    lines.flatMap((line, place) => {
      const { text } = readLine(line);
      return sides.every((side) => side[place] !== text) ? [place] : [];
    }),
  );
}

const NONE: ReadonlySet<number> = new Set();

export function RowLines({
  lines,
  firstRow,
  written = NONE,
  testId,
  inButton = false,
}: {
  lines: readonly string[];
  firstRow: number | null;
  written?: ReadonlySet<number>;
  testId?: string;
  /** inside a choice's button: lines of spans, since a button holds no list */
  inButton?: boolean;
}): ReactElement {
  const List = inButton ? 'span' : 'ul';
  const Line = inButton ? 'span' : 'li';
  return (
    <List className="row-lines mono small" data-testid={testId}>
      {lines.map((line, place) => {
        // the engine's own number, where it gives one, is the row in that side; else counted
        const { row: given, text } = readLine(line);
        const row = given ?? (firstRow === null ? null : firstRow + place);
        return (
          // lines never reorder and the same line may appear twice: its place is its identity
          // oxlint-disable-next-line react/no-array-index-key
          <Fragment key={place}>
            {/* in a button's name, a space before each line (unseen beside a line shown as a
                block), so the name never runs one line into the label or the next */}
            {inButton ? ' ' : null}
            <Line className="row-line" data-written={written.has(place) || undefined}>
              {row === null ? null : <span className="row-no">Row {row}:</span>}
              {row === null ? null : ' '}
              {text}
              {written.has(place) ? ' ' : null}
              {written.has(place) ? (
                <span className="row-written">(the edit goes here)</span>
              ) : null}
            </Line>
          </Fragment>
        );
      })}
    </List>
  );
}
