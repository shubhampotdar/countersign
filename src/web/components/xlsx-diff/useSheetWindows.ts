/**
 * One sheet of one stored version, loaded a tile at a time as its rows and columns come into
 * view (R5), so the comparison never needs the whole workbook. Each tile is asked for once; a
 * tile that failed is asked for again when the view next moves over it.
 */
import { useEffect, useRef, useState } from 'react';
import type { SheetModel } from '../../../engine/browser';
import { getSheetWindow } from '../../../shared/api/versions';
import { call } from '../../api/call';
import { errorMessage } from '../../api/client';
import { TILE_COLS, TILE_ROWS, tileKey, tilesFor, withWindow, type Span } from './sheet-windows';

export interface WindowedSheet {
  /** the cells loaded so far; undefined until the first tile arrives */
  sheet: SheetModel | undefined;
  /** tiles asked for and not yet answered */
  loading: boolean;
  /** why the last tile asked for could not be had */
  error: string | null;
}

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
  const [pending, setPending] = useState(0);
  // tiles asked for, of the sheet `of`; a new sheet starts afresh
  const asked = useRef<{ of: string | null; tiles: Set<string> }>({ of: null, tiles: new Set() });
  const current = loaded?.of === of ? loaded : null;
  const size = current?.sheet;

  const rowFrom = rows?.from ?? 0;
  const rowTo = rows?.to ?? 0;
  const colFrom = cols?.from ?? 0;
  const colTo = cols?.to ?? 0;
  const rowCount = size?.rowCount;
  const colCount = size?.colCount;
  useEffect(() => {
    if (of === null || versionId === null || !sheetName || rowFrom < 1 || colFrom < 1) return;
    if (asked.current.of !== of) asked.current = { of, tiles: new Set() };
    const known =
      rowCount === undefined || colCount === undefined ? undefined : { rowCount, colCount };
    const wanted = tilesFor({ from: rowFrom, to: rowTo }, { from: colFrom, to: colTo }, known);
    const tiles = asked.current.tiles;
    for (const tile of wanted) {
      const key = tileKey(tile);
      if (tiles.has(key)) continue;
      tiles.add(key);
      setPending((n) => n + 1);
      call(getSheetWindow, {
        params: { id: versionId },
        query: {
          sheet: sheetName,
          row: String(tile.row),
          rows: String(TILE_ROWS),
          col: String(tile.col),
          cols: String(TILE_COLS),
        },
      })
        .then((answer) => {
          // an answer for a sheet since left is dropped
          if (asked.current.of !== of) return;
          setLoaded((was) => ({
            of,
            sheet: withWindow(was?.of === of ? was.sheet : undefined, answer),
            error: null,
          }));
        })
        .catch((e: unknown) => {
          if (asked.current.of !== of) return;
          // asked for again when the view next moves over it
          tiles.delete(key);
          setLoaded((was) => ({
            of,
            sheet: was?.of === of ? was.sheet : undefined,
            error: errorMessage(e),
          }));
        })
        .finally(() => setPending((n) => n - 1));
    }
  }, [of, versionId, sheetName, rowFrom, rowTo, colFrom, colTo, rowCount, colCount]);

  return { sheet: current?.sheet, loading: pending > 0, error: current?.error ?? null };
}
