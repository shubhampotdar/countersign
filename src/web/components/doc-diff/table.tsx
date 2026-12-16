/**
 * A Word table drawn as rows and cells, its word changes in the cells they were made in. Until the
 * engine merges tables row by row (it reads a table as one block), a table whose rows or cells
 * changed in number cannot be laid as one redline: it is drawn as it was and as it is, one above
 * the other, each named.
 */
import type { ReactElement, ReactNode } from 'react';
import type { DocBlock, Segment } from '../../../engine/browser';
import { piecesOf, sameShape, tableCells, type Piece, type Side } from './pieces';

type Rows = readonly (readonly string[])[];

/** One piece of a cell: plain, put in or taken out. */
export function PieceText({ piece }: { piece: Piece }): ReactElement {
  const look =
    piece.b || piece.i || piece.u
      ? {
          fontWeight: piece.b ? 700 : undefined,
          fontStyle: piece.i ? 'italic' : undefined,
          textDecoration: piece.u ? 'underline' : undefined,
        }
      : undefined;
  if (piece.op === 'ins')
    return (
      <ins className="w" style={look}>
        {piece.text}
      </ins>
    );
  if (piece.op === 'del')
    return (
      <del className="w" style={look}>
        {piece.text}
      </del>
    );
  return look ? <span style={look}>{piece.text}</span> : <>{piece.text}</>;
}

/** A table of the given shape, each cell drawn by `renderCell`. */
function Grid({
  shape,
  renderCell,
  caption,
}: {
  shape: readonly (readonly unknown[])[];
  renderCell: (row: number, column: number) => ReactNode;
  caption?: string;
}): ReactElement {
  return (
    <table className="doc-table">
      {caption ? <caption>{caption}</caption> : null}
      <tbody>
        {shape.map((row, r) => (
          // oxlint-disable-next-line react/no-array-index-key -- a table's rows are drawn in place, in order
          <tr key={r}>
            {row.map((_, c) => (
              // oxlint-disable-next-line react/no-array-index-key -- cells are drawn in place, in order
              <td key={c}>{renderCell(r, c)}</td>
            ))}
          </tr>
        ))}
      </tbody>
    </table>
  );
}

/** A grid of a table's pieces, by row and cell (pieces.ts). */
function PiecesGrid({ cells, caption }: { cells: Piece[][][]; caption?: string }): ReactElement {
  return (
    <Grid
      shape={cells}
      caption={caption}
      renderCell={(r, c) =>
        cells[r][c].map((piece, at) => (
          // oxlint-disable-next-line react/no-array-index-key -- a cell's pieces never reorder
          <PieceText key={at} piece={piece} />
        ))
      }
    />
  );
}

/** A table with nothing changed in it, or wholly put in or taken out. */
export function WholeTable({
  rows,
  as = 'plain',
}: {
  rows: Rows;
  as?: 'plain' | 'ins';
}): ReactElement {
  return (
    <Grid
      shape={rows}
      renderCell={(r, c) => (as === 'ins' ? <ins className="w">{rows[r][c]}</ins> : rows[r][c])}
    />
  );
}

/** A changed table: one redline where the shape held, else before and after, each named. */
export function ChangedTable({
  segments,
  before,
  after,
  side,
}: {
  segments: readonly Segment[];
  before: Rows;
  after: Rows;
  side: Side;
}): ReactElement {
  const pieces = piecesOf(segments);
  if (side !== 'both' || sameShape(before, after))
    return <PiecesGrid cells={tableCells(pieces, before, after, side)} />;
  return (
    <>
      <PiecesGrid
        caption="The table before (its rows or cells changed in number)"
        cells={tableCells(pieces, before, after, 'before')}
      />
      <PiecesGrid caption="The table after" cells={tableCells(pieces, before, after, 'after')} />
    </>
  );
}

/** A block's table rows, when it is a table the reader gave rows for. */
export const rowsOf = (block: DocBlock | undefined): Rows | undefined =>
  block?.kind === 'table' && block.rows?.length ? block.rows : undefined;
