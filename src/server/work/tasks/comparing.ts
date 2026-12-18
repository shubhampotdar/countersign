/**
 * Tasks that compare versions: the diff of two stored files, following a
 * comment's anchor to a later version, "who last changed this", the built-in
 * checks, and what changed as the evidence pack lists it.
 */
import {
  type Anchor,
  type AnyDiff,
  type AnyModel,
  type AxisEntry,
  type BlockDiff,
  type CellChange,
  type CheckOutcome,
  type DocDiff,
  type DocModel,
  driversOfDetailed,
  type DriverRef,
  editsOf,
  engineFor,
  type FileKind,
  outputsFedDetailed,
  type Pos,
  type SheetDiff,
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
  KeyNotUsedReason,
} from '../../../shared/api/evidence';
import { ContractBreach, errorInfo } from '../../log';
import type { ErrorInfo } from '../protocol';
import { asWorkbook, type FoldedCell, jsonBytes, type WorkContext } from './context';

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

/**
 * What changed from base to head, as the evidence pack lists it; for a workbook, also the key
 * columns chosen that could not match a sheet's rows, one sentence each (`keyNotUsed`), which
 * the pack says only of a comparison it shows how rows were matched by.
 */
export async function evidenceChanges(
  ctx: WorkContext,
  args: { kind: FileKind; base: string; head: string },
): Promise<EvidencePack['whatChanged'] & { keyNotUsed?: string[] }> {
  const found = await diffOf(ctx, args.kind, args.base, args.head);
  if ('sheets' in found) {
    const keyNotUsed = keysNotUsed(found);
    return { ...workbookChanges(found), ...(keyNotUsed.length ? { keyNotUsed } : {}) };
  }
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
    ...matchingIn(changed),
  };
}

type RowMatching = NonNullable<EvidencePack['whatChanged']['rowMatching']>;
type RowsMatchedByKey = NonNullable<EvidencePack['whatChanged']['rowsMatchedByKey']>;

/**
 * How a workbook comparison matched each sheet's rows, as the engine says (never what a setting
 * asked for), and the sheets it matched by a key column.
 */
export function matchingIn(changed: WorkbookDiff): {
  rowMatching: RowMatching;
  rowsMatchedByKey?: RowsMatchedByKey;
} {
  const matched: RowMatching = [];
  const rowsMatchedByKey: RowsMatchedByKey = [];
  for (const s of changed.sheets) {
    const sheet = s.newName ?? s.oldName ?? '';
    if (s.rowMatching) {
      const notUsed = s.rowMatching.keyNotUsed;
      matched.push({
        sheet,
        by: s.rowMatching.by,
        uncertainRows: s.rowMatching.uncertain.length,
        // a chosen column it could not use, and why: a merge keeps it with the rest
        ...(notUsed
          ? { keyNotUsed: { column: notUsed.column, header: notUsed.header, why: notUsed.why } }
          : {}),
      });
    }
    const key = keyColumnOf(s);
    if (key) rowsMatchedByKey.push({ sheet, ...key });
  }
  return { rowMatching: matched, ...(rowsMatchedByKey.length ? { rowsMatchedByKey } : {}) };
}

/** How a workbook comparison matched rows (`matchingIn`): what a merge keeps with it. */
export type Matching = ReturnType<typeof matchingIn>;

/**
 * How the comparison of two workbooks matched rows, as the evidence says it (`evidenceChanges`),
 * without the rest of what changed: what a merge that copies the reviewed file keeps with it
 * (`writeMerge` works it out for one it writes). The comparison is the one the evidence reads,
 * worked out once.
 */
export async function rowMatching(
  ctx: WorkContext,
  args: { base: string; head: string },
): Promise<ReturnType<typeof matchingIn>> {
  const [before, after] = await Promise.all([
    ctx.models.model('xlsx', args.base),
    ctx.models.model('xlsx', args.head),
  ]);
  return matchingIn(ctx.models.workbookDiff(asWorkbook(before), asWorkbook(after)));
}

/**
 * The key column a sheet's rows were matched by, as the engine reported it (by 'key', E5): the
 * column, its header, and whether the person chose it (`named`) or the comparison found it.
 * None for a sheet matched by what its rows hold.
 */
function keyColumnOf(sheet: SheetDiff): { column: number; header: string; named: boolean } | null {
  const matching = sheet.rowMatching;
  if (matching?.by !== 'key' || !matching.key) return null;
  const { column, header, named } = matching.key;
  return { column, header, named };
}

type KeyNotUsed = NonNullable<SheetDiff['rowMatching']>['keyNotUsed'];
type EngineReason = NonNullable<KeyNotUsed>['why'];

/**
 * The evidence's reasons are the engine's, both ways: a reason the engine adds and the evidence
 * schema lacks (or one it drops) fails the type check here, never a pack at run time.
 */
export const REASONS_ARE_THE_ENGINES: [EngineReason] extends [KeyNotUsedReason]
  ? [KeyNotUsedReason] extends [EngineReason]
    ? true
    : never
  : never = true;

/** Why a chosen key column could not match a sheet's rows, as the evidence says it: one for each. */
export const WHY_NOT_KEYED: Record<KeyNotUsedReason, string> = {
  repeats: 'a value appears in it more than once',
  empty: 'a row has nothing in it',
  missing: 'the sheet has no records in it',
  unmatched: 'no value in it is in both versions',
  numbering: 'it numbers the rows, so it says where a row stands, not which record it is',
  formulas: 'its cells are formulas, so its values follow other cells, not the record',
};

/**
 * One sentence for each sheet whose chosen key column could not match its rows (the engine's
 * `keyNotUsed`): its rows were matched by what they hold, and why. Nothing is refused for it.
 */
export function keysNotUsed(changed: WorkbookDiff): string[] {
  const said: string[] = [];
  for (const s of changed.sheets) {
    const notUsed = s.rowMatching?.keyNotUsed;
    if (!notUsed) continue;
    const sheet = s.newName ?? s.oldName ?? '';
    const column = notUsed.header
      ? `column ${columnLetters(notUsed.column)} (“${notUsed.header}”)`
      : `column ${columnLetters(notUsed.column)}`;
    said.push(
      `Rows of “${sheet}” were matched by what they hold, not by ${column} as chosen: ${WHY_NOT_KEYED[notUsed.why]}.`,
    );
  }
  return said;
}

/** A 1-based column as its letters: 1 is A, 27 is AA. */
function columnLetters(column: number): string {
  let letters = '';
  for (let n = column; n > 0; n = Math.floor((n - 1) / 26))
    letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  return letters;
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

type Edit = ReturnType<typeof editsOf>[number];

const STRUCTURAL_EDITS: ReadonlySet<Edit['kind']> = new Set([
  'rowsInserted',
  'rowsDeleted',
  'colsInserted',
  'colsDeleted',
]);

/** What `traceCell` answers: the trace, or that no sheet of that name was compared. */
export type TracePart =
  | { noSuchSheet: true }
  | {
      noSuchSheet?: undefined;
      trace: { movedBy?: DriverRef[]; feeds?: string[]; notice?: string } | null;
    };

/**
 * Following formulas from one cell of a comparison of two stored workbooks, as the diff view
 * does in the browser (src/web/components/xlsx-diff/trace.ts), so the page needs neither model
 * whole: for a recalculated cell, the edits upstream of it; for an edited cell, or an inserted or
 * deleted row or column, the key outputs downstream of it. `sheet` is the sheet's name on `side`.
 * The diff and its edits are the worker's, computed once per pair.
 */
export async function traceCell(
  ctx: WorkContext,
  args: {
    a: string;
    b: string;
    side: 'new' | 'old';
    sheet: string;
    r: number;
    c: number;
    outputs: Array<{ id: number; label: string; before: Pos | null; after: Pos | null }>;
  },
): Promise<TracePart> {
  const [before, after] = (
    await Promise.all([ctx.models.model('xlsx', args.a), ctx.models.model('xlsx', args.b)])
  ).map(asWorkbook);
  const compared = ctx.models.workbookDiff(before, after);
  const onOld = args.side === 'old';
  const sheet = compared.sheets.find((x) => (onOld ? x.oldName : x.newName) === args.sheet);
  if (!sheet) return { noSuchSheet: true };
  const edits = await ctx.models.memo(`edits:${args.a}:${args.b}`, () =>
    Promise.resolve(editsOf(before, after, compared)),
  );
  const change = onOld
    ? undefined
    : sheet.changes.find((x) => x.newR === args.r && x.newC === args.c);
  const here: Pos | null =
    !onOld && sheet.newName ? { sheet: sheet.newName, r: args.r, c: args.c } : null;
  if (change?.type === 'recalc') {
    const was = sheet.oldName ? { sheet: sheet.oldName, r: change.oldR, c: change.oldC } : null;
    const { drivers, notice } = driversOfDetailed(before, after, edits, {
      after: here,
      before: was,
    });
    // the refs alone: an edit's cells are the engine's, and may be many
    const movedBy = drivers.map(({ kind, sheet: on, range, label, count, focus }) => ({
      kind,
      sheet: on,
      range,
      count,
      ...(label === undefined ? {} : { label }),
      ...(focus === undefined ? {} : { focus }),
    }));
    return { trace: notice ? { movedBy, notice } : { movedBy } };
  }
  if (!args.outputs.length) return { trace: null };
  let cells: { after?: Pos[]; before?: Pos[] } | null = null;
  if ((change?.type === 'input' || change?.type === 'formula') && here) {
    cells = { after: [here] };
  } else {
    const edit = edits.find((x) => {
      const { focus } = x;
      if (!focus || !STRUCTURAL_EDITS.has(x.kind)) return false;
      if ((focus.side === 'old') !== onOld || focus.sheet !== args.sheet) return false;
      return x.kind.startsWith('rows') ? focus.r === args.r : focus.c === args.c;
    });
    if (edit) cells = { after: edit.after, before: edit.before };
  }
  if (!cells) return { trace: null };
  const { labels, notice } = outputsFedDetailed(before, after, cells, args.outputs);
  return { trace: notice ? { feeds: labels, notice } : { feeds: labels } };
}

/** One cell a search found, on one side of a comparison, by that side's own row and column. */
export interface FoundCell {
  side: 'new' | 'old';
  r: number;
  c: number;
  /** where: in what it shows, or (only when not there) in its formula */
  in: 'value' | 'formula';
}

/** What `findInComparison` answers: the first `shown` cells found and how many, or no sheet. */
export type FindPart =
  | { noSuchSheet: true }
  | { noSuchSheet?: undefined; matches: FoundCell[]; count: number; more: boolean };

/**
 * "Find in this sheet" (a comparison the browser draws a part at a time, so its own find cannot
 * reach the rest): the cells of one compared sheet, on both sides, whose shown text or formula
 * (without its "=") holds `q`, given folded (foldForFind) and folded nowhere else, each sheet's
 * cells folded once while its workbook is kept (ModelStore.folded). `sheet` is the sheet's name in the later
 * workbook, or in the earlier for a sheet removed; a renamed sheet is searched under each name,
 * as the comparison pairs them. Each cell once, as the grid draws it: the later side's matches,
 * then the earlier side's whose cell the comparison pairs with no later match (a deleted row or
 * column, or a value the change took away), each row by row. The first `shown`, and how many
 * there are, counted up to `countMost` (`more` past it).
 */
export async function findInComparison(
  ctx: WorkContext,
  args: { a: string; b: string; sheet: string; q: string; shown: number; countMost: number },
): Promise<FindPart> {
  const [before, after] = (
    await Promise.all([ctx.models.model('xlsx', args.a), ctx.models.model('xlsx', args.b)])
  ).map(asWorkbook);
  const compared = ctx.models.workbookDiff(before, after);
  const pair =
    compared.sheets.find((x) => x.newName === args.sheet) ??
    compared.sheets.find((x) => x.newName === undefined && x.oldName === args.sheet);
  if (!pair) return { noSuchSheet: true };
  const sides = [
    { on: 'new' as const, sheet: after.sheets.find((x) => x.name === pair.newName) },
    { on: 'old' as const, sheet: before.sheets.find((x) => x.name === pair.oldName) },
  ];
  const { q } = args;
  const matches: FoundCell[] = [];
  let count = 0;
  let more = false;
  // the later side's cells found, by "row:col": an earlier cell paired with one is that cell
  const foundLater = new Set<string>();
  const rowOf = lineMap(pair.rows, pair.status);
  const colOf = lineMap(pair.cols, pair.status);
  for (const { on, sheet } of sides) {
    if (!sheet) continue;
    const found: Array<{ cell: FoldedCell; in: FoundCell['in'] }> = [];
    for (const cell of await ctx.models.folded(sheet)) {
      const where = cell.value.includes(q) ? 'value' : cell.formula?.includes(q) ? 'formula' : null;
      if (!where) continue;
      if (on === 'new') foundLater.add(`${cell.r}:${cell.c}`);
      else {
        const [r, c] = [rowOf(cell.r), colOf(cell.c)];
        // the same cell, found on the later side already: one place on the grid
        if (r !== null && c !== null && foundLater.has(`${r}:${c}`)) continue;
      }
      if (count === args.countMost) {
        more = true;
        break;
      }
      count++;
      found.push({ cell, in: where });
    }
    found.sort((x, y) => x.cell.r - y.cell.r || x.cell.c - y.cell.c);
    for (const f of found.slice(0, Math.max(0, args.shown - matches.length)))
      matches.push({ side: on, r: f.cell.r, c: f.cell.c, in: f.in });
    if (more) break;
  }
  return { matches, count, more };
}

/**
 * An earlier line's number in the later version, as a sheet's comparison pairs them; null for a
 * line deleted. A sheet compared with nothing to list keeps its lines where they were.
 */
function lineMap(
  lines: readonly AxisEntry[],
  status: SheetDiff['status'],
): (old: number) => number | null {
  if (!lines.length) return (old) => (status === 'unchanged' || status === 'renamed' ? old : null);
  const paired = new Map<number, number | null>();
  for (const line of lines) if (line.old !== null) paired.set(line.old, line.new);
  return (old) => paired.get(old) ?? null;
}
