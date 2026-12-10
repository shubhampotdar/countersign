/**
 * Key outputs: the handful of cells a reviewer actually cares about (IRR,
 * equity multiple, NOI, coverage). Reviewers first ask "what did this do to
 * the outputs?", so every draft, change request and merge reports it.
 */
import { toA1 } from './a1';
import { buildDiffContext, type DiffContext } from './diff';
import type { DriverRef } from './trace';
import { cellKey, type CellValue, type WorkbookModel } from './types';
import { formatValue, isError, numericValue, sameComputed } from './values';

/** Supplies the alignment between two models; callers with immutable cached models can memoise it. */
export type ContextFor = (from: WorkbookModel, to: WorkbookModel) => DiffContext;

export interface OutputAnchor {
  id: number;
  label: string;
  sheet: string;
  r: number;
  c: number;
}

export interface OutputReading {
  sheet: string;
  r: number;
  c: number;
  addr: string;
  value: CellValue;
  text: string;
  numFmt?: string;
}

export type OutputKind = 'percent' | 'multiple' | 'currency' | 'number' | 'other';

export interface OutputImpact {
  id: number;
  label: string;
  kind: OutputKind;
  before: OutputReading | null;
  after: OutputReading | null;
  /** after - before, in the cell's own units */
  delta: number | null;
  /** for percentages: change in basis points (1 bp = 0.01 percentage point) */
  bps: number | null;
  deltaText: string;
  changed: boolean;
  /** for an output that moved: the edits upstream of it (see trace.ts); empty when none was found */
  drivers?: DriverRef[];
  /**
   * for an output that moved but was not traced: why (TRACE_SKIPPED or
   * TRACE_INCOMPLETE from `traceOutputsDetailed`); `drivers` is then absent
   */
  driversNotice?: string;
}

/** Basis points in a whole (1 = 100%). */
const BPS_PER_UNIT = 10_000;

/** Moves of at least this many basis points are shown whole; smaller ones to a tenth. */
const WHOLE_BPS_FROM = 10;

/** Map anchors from the model they were recorded on to another model (follows row/column moves). */
export function mapOutputAnchors(
  from: WorkbookModel,
  to: WorkbookModel,
  anchors: OutputAnchor[],
  ctxFor: ContextFor = buildDiffContext,
): (OutputAnchor | null)[] {
  if (from === to) return anchors;
  const context = ctxFor(from, to);
  return anchors.map((anchor) => {
    const transform = context.transforms.get(anchor.sheet.toLowerCase());
    if (!transform?.newName) return null;
    const r = transform.rows.get(anchor.r);
    const c = transform.cols.get(anchor.c);
    if (!r || !c) return null;
    return { ...anchor, sheet: transform.newName, r, c };
  });
}

function readOutput(model: WorkbookModel, anchor: OutputAnchor | null): OutputReading | null {
  if (!anchor) return null;
  const sheet = model.sheets.find((candidate) => candidate.name === anchor.sheet);
  if (!sheet) return null;
  const cell = sheet.cells[cellKey(anchor.r, anchor.c)];
  return {
    sheet: anchor.sheet,
    r: anchor.r,
    c: anchor.c,
    addr: toA1(anchor.r, anchor.c),
    value: cell?.value ?? null,
    numFmt: cell?.numFmt,
    text: cell ? (cell.text ?? formatValue(cell.value, cell.numFmt)) : '(empty)',
  };
}

/** What kind of quantity a number format shows, which decides how a change is worded. */
export function outputKind(numFmt?: string): OutputKind {
  const format = numFmt ?? '';
  // a % inside quoted text is a literal, not a percent format
  if (format.replace(/"[^"]*%[^"]*"/g, '').includes('%')) return 'percent';
  if (/"\s*x\s*"|x$/i.test(format)) return 'multiple';
  if (/\$|€|£|¥|\[\$/.test(format)) return 'currency';
  return 'number';
}

/** `body` with the sign of `n` in front (a real minus sign; nothing for zero). */
function signed(n: number, body: string): string {
  if (n > 0) return `+${body}`;
  if (n < 0) return `−${body}`;
  return body;
}

/** "+12.5 bps", "−3 bps". */
function bpsText(delta: number): { bps: number; text: string } {
  const raw = delta * BPS_PER_UNIT;
  const bps = Math.abs(raw) >= WHOLE_BPS_FROM ? Math.round(raw) : Math.round(raw * 10) / 10;
  const magnitude = Math.abs(bps).toLocaleString('en-US', { maximumFractionDigits: 1 });
  return { bps, text: signed(bps, `${magnitude} bps`) };
}

/** "+$1,250 (+2.3%)": the change in the cell's own format, and relative to the old value. */
function amountText(delta: number, before: number, after: number, numFmt?: string): string {
  const magnitude = formatValue(Math.abs(delta), numFmt).replace(/^\((.*)\)$/, '$1');
  // a relative change only means something when the value keeps its sign
  let relative = '';
  if (before !== 0 && Math.sign(before) === Math.sign(after)) {
    const share = delta / Math.abs(before);
    relative = ` (${signed(share, `${Math.abs(share * 100).toFixed(1)}%`)})`;
  }
  return signed(delta, magnitude) + relative;
}

/** How an output changed between two readings of it. */
export function compareOutput(
  anchor: OutputAnchor,
  before: OutputReading | null,
  after: OutputReading | null,
): OutputImpact {
  const kind = outputKind(after?.numFmt ?? before?.numFmt);
  const numberBefore = before ? numericValue(before.value) : null;
  const numberAfter = after ? numericValue(after.value) : null;
  let delta: number | null = null;
  let bps: number | null = null;
  let deltaText = '—';
  let changed = false;
  if (numberBefore !== null && numberAfter !== null) {
    delta = numberAfter - numberBefore;
    // an output is a formula's value: moved when it differs at Excel's 15 significant digits
    changed = !sameComputed(numberBefore, numberAfter);
    if (!changed) {
      delta = 0;
      deltaText = 'no change';
    } else if (kind === 'percent') {
      const shown = bpsText(delta);
      bps = shown.bps;
      deltaText = shown.text;
    } else if (kind === 'multiple') {
      deltaText = signed(delta, `${Math.abs(delta).toFixed(2)}x`);
    } else {
      const numFmt = after?.numFmt ?? before?.numFmt;
      deltaText = amountText(delta, numberBefore, numberAfter, numFmt);
    }
  } else if (!before && after) {
    deltaText = 'new';
    changed = true;
  } else if (before && !after) {
    deltaText = 'no longer found';
    changed = true;
  } else if (before && after) {
    changed = JSON.stringify(before.value) !== JSON.stringify(after.value);
    if (!changed) deltaText = 'no change';
    else if (isError(after.value)) deltaText = `now ${after.value.error}`;
    else deltaText = 'changed';
  }
  return {
    id: anchor.id,
    label: anchor.label,
    kind,
    before,
    after,
    delta,
    bps,
    deltaText,
    changed,
  };
}

/**
 * Impact of going from `before` to `after` on each key output. Anchors are given
 * in `anchorModel` coordinates (usually current Main) and followed into both.
 */
export function outputImpact(
  anchorModel: WorkbookModel,
  anchors: OutputAnchor[],
  before: WorkbookModel,
  after: WorkbookModel,
  ctxFor: ContextFor = buildDiffContext,
): OutputImpact[] {
  const inBefore = mapOutputAnchors(anchorModel, before, anchors, ctxFor);
  const inAfter = mapOutputAnchors(anchorModel, after, anchors, ctxFor);
  return anchors.map((anchor, i) =>
    compareOutput(anchor, readOutput(before, inBefore[i]), readOutput(after, inAfter[i])),
  );
}
