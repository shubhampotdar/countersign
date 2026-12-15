/**
 * What two workbooks' models hold differently that a diff has no item for
 * (review 9, item 12), one phrase each: column widths, merged cells, the
 * workbook's date system and precision, and the parts beyond cells (charts,
 * pictures …). The earlier version's widths and merges are moved
 * into the later one's layout first, so what moved with inserted rows and
 * columns is not named. The diff names these after its counts ("also
 * different: …"), so it says "No changes" only of two equal models.
 *
 * Left out on purpose, as about the file rather than what it holds: a
 * cell's display text (its value and number format, compared already); a
 * value marked not recalculated (the diff's own notice); the request to be
 * recalculated on opening, which every file the engine writes makes and
 * Excel drops on saving; the count of empty cells with only a format
 * (`writtenCells`), kept for the merge budget, which changes whenever one is
 * typed into and does not say where they are; and what the engine remembers
 * of a file it wrote (`unmerged`, `faults`, `wayThrough`).
 */
import type { DiffContext } from './diff';
import type { SheetTransform } from './formula';
import type { SheetModel, WorkbookModel } from './types';
import { parseRange } from './a1';
import { listText, lostParts } from './parts';
import { bothRead, widthRuns } from './column-widths';

/** Each column's width, by column, from runs (the last definition over a column holds). */
function widthByColumn(sheet: SheetModel, asWritten: boolean): Map<number, number> {
  const out = new Map<number, number>();
  for (const [first, last, width] of widthRuns(sheet, asWritten))
    for (let c = first; c <= last; c++) out.set(c, width);
  return out;
}

/** Whether any column's width differs, the old ones where the new version moved them; widths as the parts write them. */
function widthsDiffer(a: SheetModel, b: SheetModel, to: SheetTransform): boolean {
  const asWritten = bothRead(a, b);
  const after = widthByColumn(b, asWritten);
  const seen = new Set<number>();
  for (const [col, width] of widthByColumn(a, asWritten)) {
    const there = to.cols.get(col);
    if (there === null) continue;
    seen.add(there);
    if (after.get(there) !== width) return true;
  }
  for (const col of after.keys()) if (!seen.has(col)) return true;
  return false;
}

function mergesDiffer(a: SheetModel, b: SheetModel, to: SheetTransform): boolean {
  const moved = new Set<string>();
  for (const merge of a.merges ?? []) {
    const { r1, c1, r2, c2 } = parseRange(merge);
    const top = to.rows.rangeStart(r1, r2);
    const bottom = to.rows.rangeEnd(r1, r2);
    const left = to.cols.rangeStart(c1, c2);
    const right = to.cols.rangeEnd(c1, c2);
    if (top === null || bottom === null || left === null || right === null) continue;
    moved.add(`${top}:${left}:${bottom}:${right}`);
  }
  const after = new Set(
    (b.merges ?? []).map((merge) => {
      const { r1, c1, r2, c2 } = parseRange(merge);
      return `${r1}:${c1}:${r2}:${c2}`;
    }),
  );
  return moved.size !== after.size || [...moved].some((merge) => !after.has(merge));
}

/**
 * The parts tally without the custom document properties: Countersign's own stamp
 * lives there (stamp.ts), and a file compared with itself stamped is no change.
 */
const unstamped = (parts: Record<string, number>): Record<string, number> =>
  Object.fromEntries(
    Object.entries(parts).filter(([key]) => !key.endsWith('custom-properties+xml')),
  );

/** "parts beyond the cells: 1 chart added, 2 hyperlinks on “Data” removed"; undefined when the same. */
function partsText(a: Record<string, number>, b: Record<string, number>): string | undefined {
  const added = lostParts(unstamped(b), unstamped(a));
  const removed = lostParts(unstamped(a), unstamped(b));
  const said = [
    added.length ? `${listText(added)} added` : undefined,
    removed.length ? `${listText(removed)} removed` : undefined,
  ].filter((part) => part !== undefined);
  return said.length ? `parts beyond the cells: ${said.join(', ')}` : undefined;
}

/** The phrases, in a fixed order; empty when the models agree in all of it. */
export function alsoDifferent(a: WorkbookModel, b: WorkbookModel, ctx: DiffContext): string[] {
  const out: string[] = [];
  for (const pair of ctx.match.pairs) {
    if (pair.a === null || pair.b === null) continue;
    const sheetA = a.sheets[pair.a];
    const sheetB = b.sheets[pair.b];
    const to = ctx.transforms.get(sheetA.name.toLowerCase());
    if (!to) continue;
    if (widthsDiffer(sheetA, sheetB, to)) out.push(`column widths on “${sheetB.name}”`);
    if (mergesDiffer(sheetA, sheetB, to)) out.push(`merged cells on “${sheetB.name}”`);
  }
  if (Boolean(a.date1904) !== Boolean(b.date1904))
    out.push(
      `dates counted from ${b.date1904 ? '1904' : '1900'} (were from ${a.date1904 ? '1904' : '1900'})`,
    );
  if (Boolean(a.precisionAsDisplayed) !== Boolean(b.precisionAsDisplayed))
    out.push(
      b.precisionAsDisplayed
        ? 'Excel calculates with numbers as they are shown (precision as displayed)'
        : 'Excel no longer calculates with numbers as they are shown',
    );
  const parts = a.parts && b.parts ? partsText(a.parts, b.parts) : undefined;
  if (parts) out.push(parts);
  return out;
}
