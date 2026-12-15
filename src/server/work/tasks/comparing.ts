/**
 * Tasks that compare versions: the diff of two stored files, following a
 * comment's anchor to a later version, "who last changed this", the built-in
 * checks, and what changed as the evidence pack lists it.
 */
import {
  type Anchor,
  type AnyDiff,
  type AnyModel,
  type BlockDiff,
  type CellChange,
  type CheckOutcome,
  type DocDiff,
  type DocModel,
  engineFor,
  type FileKind,
  type WorkbookDiff,
} from '../../../engine';
import type { z } from 'zod';
import type { ItemChange } from '../../../engine/items';
import {
  DocCounts,
  type DiffCounts,
  SheetCounts,
  WorkbookCounts,
} from '../../../shared/api/engine';
import type {
  EvidenceCellChange,
  EvidenceItemChange,
  EvidencePack,
  EvidenceStructuralChange,
} from '../../../shared/api/evidence';
import { ContractBreach, errorInfo } from '../../log';
import type { ErrorInfo } from '../protocol';
import { asWorkbook, jsonBytes, type WorkContext } from './context';

/** The diff of two stored versions of a file. */
async function diffOf(ctx: WorkContext, kind: FileKind, a: string, b: string): Promise<AnyDiff> {
  const [before, after] = await Promise.all([ctx.models.model(kind, a), ctx.models.model(kind, b)]);
  // a workbook's diff shares its row alignment with key-output tracing
  if (kind === 'xlsx') return ctx.models.workbookDiff(asWorkbook(before), asWorkbook(after));
  return engineFor('docx').diff(asDocument(before), asDocument(after));
}

function asDocument(model: AnyModel): DocModel {
  if (!('blocks' in model)) throw new Error('Expected a document model');
  return model;
}

/** The diff of two stored files: its counts and summary, and the whole of it as JSON. */
export async function diff(
  ctx: WorkContext,
  args: { kind: FileKind; a: string; b: string },
): Promise<{ counts: DiffCounts; summary: string; json: Uint8Array }> {
  const found = await diffOf(ctx, args.kind, args.a, args.b);
  return { counts: countsOf(found), summary: found.summary, json: jsonBytes(found) };
}

/**
 * The lists of other items a diff carries besides cells and paragraphs; a
 * diff stored before a list existed lacks it, and it counts as empty.
 */
const ITEM_LISTS = [
  'definedNames',
  'cellNotes',
  'dataValidations',
  'conditionalFormats',
  'sheetOrder',
  'sheetVisibility',
  'tables',
  'headersFooters',
  'notes',
] as const;

/** Every item change a diff carries, in the order of ITEM_LISTS. */
export function itemChanges(found: AnyDiff): ItemChange[] {
  const lists = found as Partial<Record<(typeof ITEM_LISTS)[number], ItemChange[]>>;
  return ITEM_LISTS.flatMap((name) => lists[name] ?? []);
}

/**
 * The engine's counts, as it gave them: every number a page shows of a
 * comparison (`changes`, the one count of changes, among them) is the
 * engine's own, and the server counts nothing itself. The contract requires
 * each (DiffCounts); counts without one are from an engine that counted otherwise.
 */
export function countsOf(found: AnyDiff): DiffCounts {
  const missing = notGiven('counts', 'sheets' in found ? WorkbookCounts : DocCounts, found.counts);
  // each sheet's counts are sent with the comparison, and shown as they are too
  if ('sheets' in found)
    found.sheets.forEach((sheet, i) =>
      missing.push(...notGiven(`sheets.${i}.counts`, SheetCounts, sheet.counts)),
    );
  if (missing.length) throw new ContractBreach('The comparison', missing);
  return found.counts as DiffCounts;
}

/** The fields of `value` that `declared` requires and it does not give as declared. */
export function notGiven(where: string, declared: z.ZodType, value: unknown): string[] {
  const checked = declared.safeParse(value);
  return checked.success ? [] : checked.error.issues.map((i) => [where, ...i.path].join('.'));
}

/** Follow an anchor from one stored version to another; null when what it pointed at is gone. */
export async function mapAnchor(
  ctx: WorkContext,
  args: { kind: FileKind; a: string; b: string; anchor: Anchor },
): Promise<Anchor | null> {
  const [from, to] = await Promise.all([
    ctx.models.model(args.kind, args.a),
    ctx.models.model(args.kind, args.b),
  ]);
  return engineFor(args.kind).mapAnchor(from, to, args.anchor);
}

/**
 * Which of `blobs` (Main's versions, newest first) last changed what `anchor`
 * points at in the newest, following it back through inserted and deleted
 * rows; the oldest when none did, null when it did not exist there.
 */
export async function blame(
  ctx: WorkContext,
  args: { kind: FileKind; blobs: string[]; anchor: Anchor },
): Promise<number | null> {
  const { blobs } = args;
  let current: Anchor | null = args.anchor;
  for (let i = 0; i < blobs.length - 1 && current; i++) {
    const found = await diffOf(ctx, args.kind, blobs[i + 1], blobs[i]);
    if (changedAt(found, current)) return i;
    current = previousAnchor(found, current);
  }
  return current && blobs.length ? blobs.length - 1 : null;
}

/** Did this diff change what the anchor (in the newer version) points at? */
function changedAt(found: AnyDiff, a: Anchor): boolean {
  if ('sheets' in found) {
    const sheet = found.sheets.find((s) => s.newName === a.sheet);
    if (!sheet) return false;
    if (sheet.status === 'added') return true;
    if (sheet.rows.some((e) => e.new === a.r && e.status === 'inserted')) return true;
    if (sheet.cols.some((e) => e.new === a.c && e.status === 'inserted')) return true;
    return sheet.changes.some((c) => c.newR === a.r && c.newC === a.c && c.type !== 'recalc');
  }
  const block = found.blocks.find((b) => b.newIndex === a.block);
  return !!block && block.status !== 'same';
}

/** The same anchor in the older version of a diff; null when it did not exist there. */
function previousAnchor(found: AnyDiff, a: Anchor): Anchor | null {
  if ('sheets' in found) {
    const sheet = found.sheets.find((s) => s.newName === a.sheet);
    if (!sheet?.oldName) return null;
    const r = sheet.rows.find((e) => e.new === a.r)?.old;
    const c = sheet.cols.find((e) => e.new === a.c)?.old;
    if (!r || !c) return null;
    return { ...a, sheet: sheet.oldName, r, c };
  }
  const block = found.blocks.find((b) => b.newIndex === a.block);
  if (block?.oldIndex === null || block?.oldIndex === undefined) return null;
  return { ...a, block: block.oldIndex };
}

/** The built-in checks of a kind of file, in the order they run. */
export function checkList(
  _ctx: WorkContext,
  args: { kind: FileKind },
): Array<{ key: string; name: string }> {
  return engineFor(args.kind).checks.map((check) => ({ key: check.key, name: check.name }));
}

/**
 * Run every built-in check on base -> head. A check that throws has failed;
 * what it threw can quote the file, so its outcome says only that it could not
 * finish, and `crashed` has what the log may record.
 */
export async function checks(
  ctx: WorkContext,
  args: { kind: FileKind; base: string; head: string },
): Promise<{ outcomes: CheckOutcome[]; crashed: Array<{ key: string } & ErrorInfo> }> {
  const [base, head] = await Promise.all([
    ctx.models.model(args.kind, args.base),
    ctx.models.model(args.kind, args.head),
  ]);
  const found = await diffOf(ctx, args.kind, args.base, args.head);
  const crashed: Array<{ key: string } & ErrorInfo> = [];
  const outcomes = engineFor(args.kind).checks.map((check): CheckOutcome => {
    try {
      return check.run({ kind: args.kind, base, head, diff: found });
    } catch (error) {
      crashed.push({ key: check.key, ...errorInfo(error) });
      return { status: 'failed', summary: 'The check could not finish.', findings: [] };
    }
  });
  return { outcomes, crashed };
}

/** What changed from base to head, as the evidence pack lists it. */
export async function evidenceChanges(
  ctx: WorkContext,
  args: { kind: FileKind; base: string; head: string },
): Promise<EvidencePack['whatChanged']> {
  const found = await diffOf(ctx, args.kind, args.base, args.head);
  if ('sheets' in found) return workbookChanges(found);
  const [before, after] = await Promise.all([
    ctx.models.model('docx', args.base),
    ctx.models.model('docx', args.head),
  ]);
  return documentChanges(found, before, after);
}

/** How the pack names each kind of cell change. */
const CELL_TYPES: Record<CellChange['type'], string> = {
  input: 'input changed',
  formula: 'formula changed',
  format: 'formatting changed',
  recalc: 'value recalculated',
};

/** One side of a cell change: its value as text, its formula and number format. */
const side = (snap: CellChange['before']) => ({
  value: snap?.text ?? '',
  formula: snap?.formula ? `=${snap.formula}` : null,
  ...(snap?.numFmt ? { numberFormat: snap.numFmt } : {}),
});

/** A cell change as the pack lists it: the engine's whole, its values as text and its rows and columns as addresses. */
function cellEntry(sheet: string, c: CellChange): EvidenceCellChange {
  const type = c.hardcoded ? 'formula replaced by a typed value' : CELL_TYPES[c.type];
  return {
    sheet,
    cell: c.newAddr,
    wasCell: c.oldAddr !== c.newAddr ? c.oldAddr : undefined,
    label: c.label ?? null,
    type,
    ...(c.formatToo ? { formatToo: true as const } : {}),
    before: side(c.before),
    after: side(c.after),
  };
}

/**
 * Every cell change the comparison lists (typed, formula, formatting and
 * recalculated), every line as the engine gave it, and the other lists' entries
 * whole: each number the pack gives is the entries it lists.
 */
function workbookChanges(changed: WorkbookDiff): EvidencePack['whatChanged'] {
  const cells: EvidenceCellChange[] = [];
  const structural: EvidenceStructuralChange[] = [];
  for (const s of changed.sheets) {
    // a sheet changed names the sheet on at least one side
    const sheet = s.newName ?? s.oldName ?? '';
    if (s.status === 'added' || s.status === 'removed' || s.status === 'renamed')
      structural.push({ kind: `sheet-${s.status}`, sheet, from: s.oldName });
    for (const st of s.structural) structural.push({ ...st, sheet });
    for (const c of s.changes) cells.push(cellEntry(sheet, c));
  }
  return {
    summary: changed.summary,
    changes: countsOf(changed).changes,
    recalculatedCells: changed.counts.recalc,
    cells,
    structural,
    items: itemChanges(changed).map(itemEntry),
    alsoDifferent: changed.alsoDifferent ?? [],
    notices: changed.notices ?? [],
    notRecalculated: changed.notRecalculated ?? [],
  };
}

/** An entry of the other lists, the engine's whole (`sheet` null where it has none). */
function itemEntry(item: ItemChange): EvidenceItemChange {
  return { ...item, sheet: item.sheet ?? null };
}

function changeOf(b: BlockDiff): string {
  if (!b.move) return b.status;
  return b.move.edited ? 'moved and edited' : 'moved';
}

/** Changed paragraphs with their text before and after. A move is listed once, at its new place. */
function documentChanges(
  changed: DocDiff,
  before: DocModel,
  after: DocModel,
): EvidencePack['whatChanged'] {
  const textBefore = (b: BlockDiff): string | null => {
    if (b.oldIndex !== null) return before.blocks[b.oldIndex]?.text ?? null;
    // the inserted half of a move: the old text is at the deleted half
    const from = b.move?.from;
    const oldIndex = from === undefined ? null : changed.blocks[from]?.oldIndex;
    if (oldIndex === null || oldIndex === undefined) return null;
    return before.blocks[oldIndex]?.text ?? null;
  };
  return {
    summary: changed.summary,
    changes: countsOf(changed).changes,
    paragraphs: changed.blocks
      .filter((b) => b.status !== 'same' && !(b.move && b.status === 'deleted'))
      .map((b) => ({
        change: changeOf(b),
        section: b.section ?? null,
        ...(b.formatChanged ? { formatChanged: true as const } : {}),
        ...(b.styleChanged ? { styleChanged: true as const } : {}),
        before: textBefore(b),
        after: b.newIndex !== null ? (after.blocks[b.newIndex]?.text ?? null) : null,
      })),
    items: itemChanges(changed).map(itemEntry),
    alsoDifferent: changed.alsoDifferent ?? [],
    notices: changed.notices ?? [],
    notRecalculated: [],
  };
}
