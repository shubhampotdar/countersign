/**
 * Tasks on key outputs: where each sits in a workbook, and what going from
 * one workbook to another does to them, with the edits upstream of each
 * output that moved. Outputs are stored with the version their coordinates
 * refer to and followed from there through inserted and deleted rows.
 */
import {
  mapOutputAnchors,
  type OutputAnchor,
  type OutputImpact,
  outputImpact as impactOf,
  traceOutputsDetailed,
  type WorkbookModel,
} from '../../../engine';
import type { ModelRef, WorkContext } from './context';

/** A key output as a task needs it: `anchor` is the stored file its coordinates refer to. */
export interface OutputSpec {
  id: number;
  label: string;
  sheet: string;
  r: number;
  c: number;
  anchor: string;
}

type Cell = { sheet: string; r: number; c: number };

/** Where a key output sits in one workbook; null when its cell no longer exists there. */
export interface OutputPosition {
  id: number;
  label: string;
  pos: Cell | null;
}

function anchorOf(o: OutputSpec): OutputAnchor {
  return { id: o.id, label: o.label, sheet: o.sheet, r: o.r, c: o.c };
}

/** Outputs grouped by the stored file their coordinates refer to. */
function byAnchor(outputs: OutputSpec[]): Map<string, OutputSpec[]> {
  const groups = new Map<string, OutputSpec[]>();
  for (const o of outputs) groups.set(o.anchor, [...(groups.get(o.anchor) ?? []), o]);
  return groups;
}

/** Each output followed into `target`, by id; an output whose cell is gone is missing. */
export async function locate(
  ctx: WorkContext,
  outputs: OutputSpec[],
  target: WorkbookModel,
): Promise<Map<number, OutputAnchor>> {
  const found = new Map<number, OutputAnchor>();
  for (const [anchor, group] of byAnchor(outputs)) {
    const from = await ctx.models.model('xlsx', anchor);
    const mapped = mapOutputAnchors(from, target, group.map(anchorOf), ctx.models.diffContext);
    for (const m of mapped) if (m) found.set(m.id, m);
  }
  return found;
}

/** Where each output sits in a workbook. */
export async function positions(
  ctx: WorkContext,
  args: { outputs: OutputSpec[]; target: ModelRef },
): Promise<OutputPosition[]> {
  const found = await locate(ctx, args.outputs, await ctx.models.workbook(args.target));
  return args.outputs.map((o) => {
    const m = found.get(o.id);
    return { id: o.id, label: o.label, pos: m ? { sheet: m.sheet, r: m.r, c: m.c } : null };
  });
}

function positionOf(reading: OutputImpact['after']): Cell | null {
  return reading ? { sheet: reading.sheet, r: reading.r, c: reading.c } : null;
}

/**
 * What going from `before` to `after` does to each output. An output that
 * moved lists its drivers, the edits upstream of it, or says why it was not
 * traced. With `focus`, each driver's "where to look" moves to the workbooks
 * the Changes view shows instead (they differ when Main moved on since the
 * draft started); a driver that cannot be placed there keeps no link.
 */
export async function impact(
  ctx: WorkContext,
  args: {
    outputs: OutputSpec[];
    before: ModelRef;
    after: ModelRef;
    focus?: { before: ModelRef; after: ModelRef };
  },
): Promise<OutputImpact[]> {
  if (!args.outputs.length) return [];
  const { models } = ctx;
  const before = await models.workbook(args.before);
  const after = await models.workbook(args.after);
  const byId = new Map<number, OutputImpact>();
  for (const [anchor, group] of byAnchor(args.outputs)) {
    const from = await models.model('xlsx', anchor);
    for (const row of impactOf(from, group.map(anchorOf), before, after, models.diffContext))
      byId.set(row.id, row);
  }
  const rows = args.outputs.flatMap((o) => byId.get(o.id) ?? []);
  if (before === after || !rows.some((r) => r.changed)) return rows;
  const traced = traceOutputsDetailed(
    before,
    after,
    models.workbookDiff(before, after),
    rows
      .filter((r) => r.changed)
      .map((r) => ({ id: r.id, before: positionOf(r.before), after: positionOf(r.after) })),
  );
  const withDrivers = rows.map((r): OutputImpact => {
    if (!r.changed) return r;
    const drivers = traced.drivers.get(r.id);
    if (drivers) return { ...r, drivers };
    return traced.notice ? { ...r, driversNotice: traced.notice } : r;
  });
  if (!args.focus) return withDrivers;
  return refocus(
    ctx,
    withDrivers,
    { before, after },
    {
      before: await models.workbook(args.focus.before),
      after: await models.workbook(args.focus.after),
    },
  );
}

interface Pair {
  before: WorkbookModel;
  after: WorkbookModel;
}

function refocus(ctx: WorkContext, rows: OutputImpact[], from: Pair, to: Pair): OutputImpact[] {
  if (from.after === to.after && from.before === to.before) return rows;
  return rows.map((row) => {
    if (!row.drivers) return row;
    const drivers = row.drivers.map((driver) => {
      const focus = driver.focus;
      if (!focus) return driver;
      const context =
        focus.side === 'old'
          ? ctx.models.diffContext(from.before, to.before)
          : ctx.models.diffContext(from.after, to.after);
      const transform = context.transforms.get(focus.sheet.toLowerCase());
      const r = transform?.rows.get(focus.r);
      const c = transform?.cols.get(focus.c);
      if (!transform?.newName || !r || !c) return { ...driver, focus: undefined };
      return { ...driver, focus: { ...focus, sheet: transform.newName, r, c } };
    });
    return { ...row, drivers };
  });
}
