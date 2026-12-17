/**
 * How a paragraph is drawn: its heading or paragraph element, its formatted
 * runs, its word changes in place (formatted as their words are), a table as
 * rows and cells, and the clickable wrapper the diff and the read-only view put
 * around it.
 */
import { type CSSProperties, type KeyboardEvent, type ReactElement, type ReactNode } from 'react';
import type { DocBlock, Segment } from '../../../engine/browser';
import { heldModifier } from '../../keyboard';
import { piecesOf, withRuns, type Side } from './pieces';
import { ChangedTable, PieceText, rowsOf, WholeTable } from './table';

export type { Side } from './pieces';

export function BlockShell({
  block,
  children,
}: {
  block: DocBlock | undefined;
  children: ReactNode;
}): ReactElement {
  if (!block) return <p>{children}</p>;
  if (block.level === 0) return <h1 className="doc-title">{children}</h1>;
  if (block.level !== undefined) return <h2 className="doc-h">{children}</h2>;
  if (block.align === 'center') return <p className="centered">{children}</p>;
  // a table is drawn as one (table.tsx), which a <p> may not hold; one the reader gave no rows for is its text
  if (block.kind === 'table') {
    return rowsOf(block) ? (
      <div className="doc-table-wrap">{children}</div>
    ) : (
      <p style={{ whiteSpace: 'pre-wrap', fontFamily: 'var(--mono)', fontSize: 12 }}>{children}</p>
    );
  }
  return <p>{children}</p>;
}

/**
 * Word changes in place: inserted words underlined, deleted ones struck through (or one side
 * only). Given the paragraph before and after, each word keeps its bold, italic and underline, and
 * a table is drawn as rows and cells with each change in its cell.
 */
export function Segs({
  segs,
  show = 'both',
  before,
  after,
}: {
  segs: Segment[];
  show?: Side;
  before?: DocBlock;
  after?: DocBlock;
}): ReactElement {
  const rowsBefore = rowsOf(before);
  const rowsAfter = rowsOf(after);
  if (rowsBefore && rowsAfter)
    return (
      <ChangedTable
        segments={segs}
        before={rowsBefore}
        after={rowsAfter}
        side={show}
        spansBefore={before?.spans}
        spansAfter={after?.spans}
      />
    );
  const pieces = withRuns(piecesOf(segs), before?.runs, after?.runs, show).filter(
    (piece) =>
      !(show === 'before' && piece.op === 'ins') && !(show === 'after' && piece.op === 'del'),
  );
  return (
    <>
      {pieces.map((piece, position) => (
        // oxlint-disable-next-line react/no-array-index-key -- word pieces have no identity and never reorder
        <PieceText key={position} piece={piece} />
      ))}
    </>
  );
}

/** A paragraph's text with its bold, italic and underlined runs; a table as rows and cells. */
export function RunsText({ block, as }: { block: DocBlock; as?: 'ins' }): ReactElement {
  const rows = rowsOf(block);
  if (rows) return <WholeTable rows={rows} spans={block.spans} as={as} />;
  if (as === 'ins') return <ins className="w">{block.text}</ins>;
  if (!block.runs?.length) return <>{block.text}</>;
  return (
    <>
      {block.runs.map((run, position) => (
        <span
          // oxlint-disable-next-line react/no-array-index-key -- runs are fixed pieces of one paragraph, in reading order
          key={position}
          style={{
            fontWeight: run.b ? 700 : undefined,
            fontStyle: run.i ? 'italic' : undefined,
            textDecoration: run.u ? 'underline' : undefined,
          }}
        >
          {run.text}
        </span>
      ))}
    </>
  );
}

/**
 * A paragraph on the page that selects it when clicked. It stays a <div>
 * with a button role because it holds the paragraph's own heading or <p>,
 * which a <button> may not contain.
 */
export function ClickableBlock({
  className,
  style,
  onActivate,
  children,
  ...data
}: {
  className: string;
  style?: CSSProperties;
  onActivate: () => void;
  children: ReactNode;
  'data-bi'?: number;
  'data-testid'?: string;
}): ReactElement {
  const onKeyDown = (e: KeyboardEvent): void => {
    if ((e.key === 'Enter' || e.key === ' ') && !heldModifier(e)) {
      e.preventDefault();
      onActivate();
    }
  };
  return (
    <div
      // oxlint-disable-next-line jsx-a11y/prefer-tag-over-role -- holds headings and paragraphs, which a <button> may not contain
      role="button"
      tabIndex={0}
      className={className}
      style={style}
      onClick={onActivate}
      onKeyDown={onKeyDown}
      {...data}
    >
      {children}
    </div>
  );
}
