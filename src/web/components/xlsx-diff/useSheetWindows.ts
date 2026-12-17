/**
 * One sheet of one stored version, loaded a tile at a time as its rows and columns come into
 * view (R5), so the comparison never needs the whole workbook. The tiles are asked for a few at
 * a time (TileQueue); what is in so far is merged into one sparse sheet model.
 */
import { useEffect, useMemo, useState } from 'react';
import type { SheetModel } from '../../../engine/browser';
import { getSheetWindow } from '../../../shared/api/versions';
import { call } from '../../api/call';
import {
  TILE_COLS,
  TILE_ROWS,
  tileKey,
  tileOf,
  tilesFor,
  type Span,
  type Tile,
} from './sheet-windows';
import { TileQueue, type TileState } from './tile-queue';

export interface WindowedSheet {
  /** the cells loaded so far; undefined until the first tile arrives */
  sheet: SheetModel | undefined;
  /** tiles in view not in yet */
  loading: boolean;
  /** why the last tile asked for could not be had */
  error: string | null;
  /** whether the tile holding a cell of this version is in, on its way, or failed */
  stateOf: (r: number, c: number) => TileState;
  /** asks again for the tiles in view that failed */
  retry: () => void;
  /**
   * the sheet once the tiles holding these cells (of this version) are in, fetched if need be;
   * refused with why if one cannot be had, or if they span more than COPY_TILES_MOST tiles
   */
  cellsFor: (cells: { r: number; c: number }[]) => Promise<SheetModel | undefined>;
}

/** A copy fetches at most this many tiles of a version (each 100 rows by 50 columns). */
export const COPY_TILES_MOST = 20;

interface Loaded {
  /** the version and sheet these are of, so a new sheet never shows the last one's cells */
  of: string;
  sheet: SheetModel | undefined;
  error: string | null;
}

export function useSheetWindows({
  versionId,
  sheetName,
  rows,
  cols,
}: {
  /** null: this side is not drawn from windows (or has no such sheet) */
  versionId: number | null;
  sheetName: string | undefined;
  /** the rows and columns of this version in view; null when none is */
  rows: Span | null;
  cols: Span | null;
}): WindowedSheet {
  const of = versionId !== null && sheetName ? `${versionId}>${sheetName}` : null;
  const [loaded, setLoaded] = useState<Loaded | null>(null);
  // bumped when a tile's state changes, so what depends on it is drawn again
  const [, setTurn] = useState(0);
  const current = loaded?.of === of ? loaded : null;

  // one queue a sheet (made here, which asks for nothing): a sheet left stops its own
  const tiles = useMemo(() => {
    if (of === null || versionId === null || !sheetName) return null;
    const sheet = sheetName;
    return new TileQueue({
      load: (tile) =>
        call(getSheetWindow, {
          params: { id: versionId },
          query: {
            sheet,
            row: String(tile.row),
            rows: String(TILE_ROWS),
            col: String(tile.col),
            cols: String(TILE_COLS),
          },
        }),
      onSheet: (model) => setLoaded({ of, sheet: model, error: null }),
      onError: (words) =>
        setLoaded((was) => ({ of, sheet: was?.of === of ? was.sheet : undefined, error: words })),
      onChange: () => setTurn((n) => n + 1),
    });
  }, [of, versionId, sheetName]);
  useEffect(() => {
    tiles?.start();
    return () => tiles?.stop();
  }, [tiles]);

  const rowFrom = rows?.from ?? 0;
  const rowTo = rows?.to ?? 0;
  const colFrom = cols?.from ?? 0;
  const colTo = cols?.to ?? 0;
  const rowCount = current?.sheet?.rowCount;
  const colCount = current?.sheet?.colCount;
  useEffect(() => {
    if (!tiles || rowFrom < 1 || colFrom < 1) return;
    const known =
      rowCount === undefined || colCount === undefined ? undefined : { rowCount, colCount };
    tiles.show(tilesFor({ from: rowFrom, to: rowTo }, { from: colFrom, to: colTo }, known));
  }, [tiles, rowFrom, rowTo, colFrom, colTo, rowCount, colCount]);

  return {
    sheet: current?.sheet,
    loading: tiles?.busy ?? of !== null,
    error: current?.error ?? null,
    stateOf: (r, c) => tiles?.stateOf(tileOf(r, c)) ?? 'loading',
    retry: () => tiles?.retry(),
    cellsFor: (cells) => {
      if (!tiles) return Promise.resolve(undefined);
      const needed = new Map<string, Tile>();
      for (const { r, c } of cells) needed.set(tileKey(tileOf(r, c)), tileOf(r, c));
      if (needed.size > COPY_TILES_MOST) {
        return Promise.reject(
          new Error(
            `The cells lie across ${needed.size} parts of the sheet, more than the ${COPY_TILES_MOST} fetched for one copy. Choose a smaller range.`,
          ),
        );
      }
      // the queue's own sheet: in as soon as the tiles are, before the page draws them
      return tiles.need([...needed.values()]).then(() => tiles.sheet);
    },
  };
}
