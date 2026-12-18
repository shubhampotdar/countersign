/**
 * Cells whose text a window cut to TEXT_SHOWN are read whole, one at a time, before a copy: a
 * copy of what is drawn would put the cut text on the clipboard as if it were all of it. A copy
 * that cannot have every such cell whole is refused, saying which and why, never made cut short.
 */
import type { SheetModel } from '../../../engine/browser';
import { CELL_TEXT_MOST, type CellText } from '../../../shared/api/versions';
import { toApiError } from '../../api/client';
import { a1, cellKey } from '../sheet-grid/addresses';
import type { WindowedSheetModel } from './sheet-windows';

/**
 * The most cut cells read whole for one copy: each is a read counted against the person's sheet
 * reads, so a range full of long texts is refused rather than spending them all.
 */
export const CUT_CELLS_MOST = 50;

/** Reads at once: enough that a few dozen cells come quickly, few enough not to crowd the server. */
const READS_AT_ONCE = 4;

/** Reads one cell of this version's sheet whole. */
export type ReadWhole = (r: number, c: number) => Promise<CellText>;

/** Words for a cell still cut by the server: no copy of it is whole. */
export const tooLongForExcel = (at: string): string =>
  `${at} holds more than ${CELL_TEXT_MOST.toLocaleString('en-US')} characters, more than Excel keeps in a cell, so it cannot be copied whole.`;

/** The sheet with every cut cell among `wanted` read whole; throws, saying why, if one cannot be. */
export async function withWholeCells(
  sheet: WindowedSheetModel | undefined,
  wanted: { r: number; c: number }[],
  readWhole: ReadWhole,
): Promise<SheetModel | undefined> {
  const cut = sheet?.cut;
  if (!sheet || !cut) return sheet;
  const reads = wanted.filter(({ r, c }) => cut.has(cellKey(r, c)));
  if (reads.length === 0) return sheet;
  if (reads.length > CUT_CELLS_MOST) {
    throw new Error(
      `${reads.length} of these cells are longer than the page shows, and at most ${CUT_CELLS_MOST} are read whole for one copy. Choose a smaller range.`,
    );
  }
  const cells = { ...sheet.cells };
  const readOne = async ({ r, c }: { r: number; c: number }): Promise<void> => {
    const at = a1(r, c);
    const whole = await readWhole(r, c).catch((e: unknown) => {
      throw new Error(
        `${at} is longer than the page shows, and it could not be read whole: ${toApiError(e).message}`,
      );
    });
    if (whole.clipped) throw new Error(tooLongForExcel(at));
    if (whole.cell) cells[cellKey(r, c)] = whole.cell;
    else delete cells[cellKey(r, c)];
  };
  const queue = [...reads];
  const worker = async (): Promise<void> => {
    for (let next = queue.shift(); next; next = queue.shift()) await readOne(next);
  };
  await Promise.all(Array.from({ length: Math.min(READS_AT_ONCE, reads.length) }, worker));
  return { ...sheet, cells };
}
