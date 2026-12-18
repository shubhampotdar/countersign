/**
 * One sheet of one stored version, loaded a tile at a time as its rows and columns come into
 * view (R5), so the comparison never needs the whole workbook. The tiles are asked for a few at
 * a time (TileQueue); what is in so far is merged into one sparse sheet model.
 */
import { useEffect, useMemo, useState } from 'react';
import type { SheetModel } from '../../../engine/browser';
import { getCellText, getSheetWindow } from '../../../shared/api/versions';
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
import type { WindowedSheetModel } from './sheet-windows';
import { withWholeCells, type ReadWhole } from './whole-cells';
import { cellKey } from '../sheet-grid/addresses';

export interface WindowedSheet {
  /** the cells loaded so far; undefined until the first tile arrives */
  sheet: SheetModel | undefined;
  /** tiles in view not in yet */
  loading: boolean;
  /** why the last tile asked for could not be had */
  error: string | null;
  /** waiting as the server said before asking again: busy, not failed */
  serverBusy: boolean;
  /** whether the tile holding a cell of this version is in, on its way, or failed */
  stateOf: (r: number, c: number) => TileState;
  /** asks again for the tiles in view that failed */
  retry: () => void;
  /**
   * the sheet once the tiles holding these cells (of this version) are in, fetched if need be, a
   * few at a time as the queue asks for any (the grid limits a copy by its cells); refused with
   * why if one cannot be had
   */
  cellsFor: (cells: { r: number; c: number }[]) => Promise<SheetModel | undefined>;
  /** whether the window cut this cell's text: what is drawn of it is not all of it */
  isCut: (r: number, c: number) => boolean;
  /** reads one cell whole, past what a window shows */
  readWhole: ReadWhole;
}

interface Loaded {
  /** the version and sheet these are of, so a new sheet never shows the last one's cells */
  of: string;
  sheet: WindowedSheetModel | undefined;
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

  const readWhole: ReadWhole = (r, c) => {
    if (versionId === null || !sheetName)
      return Promise.reject(new Error('This sheet is not open.'));
    return call(getCellText, {
      params: { id: versionId },
      query: { sheet: sheetName, row: String(r), col: String(c) },
    });
  };
  return {
    sheet: current?.sheet,
    loading: tiles?.busy ?? of !== null,
    error: current?.error ?? null,
    serverBusy: tiles?.serverBusy ?? false,
    stateOf: (r, c) => tiles?.stateOf(tileOf(r, c)) ?? 'loading',
    retry: () => tiles?.retry(),
    cellsFor: (cells) => {
      if (!tiles) return Promise.resolve(undefined);
      const needed = new Map<string, Tile>();
      for (const { r, c } of cells) needed.set(tileKey(tileOf(r, c)), tileOf(r, c));
      // the queue's own sheet: in as soon as the tiles are, before the page draws them; then
      // what the windows cut is read whole, so nothing is copied cut short
      return tiles
        .need([...needed.values()])
        .then(() => withWholeCells(tiles.sheet, cells, readWhole));
    },
    isCut: (r, c) => current?.sheet?.cut?.has(cellKey(r, c)) ?? false,
    readWhole,
  };
}
