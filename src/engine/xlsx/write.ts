/**
 * Writing models back to real .xlsx files.
 *
 * The output is always built on top of a real source workbook (Main's file for
 * merges). The patch writer (patch.ts) edits that package in place and keeps
 * everything it does not touch; when it cannot, the ExcelJS rebuild
 * (rebuild.ts) writes the file and the outcome says what may have been lost.
 * Edits made in the browser (typed values, inserted and deleted rows) go
 * through the same writers.
 */
import { collectGarbage } from '../common/collect-garbage';
import {
  checkLimit,
  EngineLimitError,
  limitsOf,
  type Limits,
  type ReadOptions,
} from '../common/limits';
import { must } from '../common/must';
import { formOfPackage } from '../common/namespaces';
import type { WriteOutcome } from '../types';
import { MAX_ROW, quoteSheetName, toA1 } from './a1';
import {
  checkCellEdit,
  coveredByMerge,
  cutsSpan,
  insideSpan,
  renamesTableColumn,
  ambiguousDate,
  noSuchSheet,
  spillsTyped,
  sheetFull,
  unknownKind,
  type CellEdit,
} from './edits';
import { cutByRowEdit, spanRanges } from './spans';
import { headerAt, tablesOf } from './tables';
import { AxisMap, transformFormula, type SheetTransform } from './formula';
import { openPackage, partText } from './package';
import { rowSettings } from './row-attributes';
import { placeItems } from './items-merge';
import { patchKeepsItems, writeItems } from './items-write';
import { modelOf, readWorkbook } from './parse';
import { inventory, listText, lostParts } from './parts';
import { patchXlsx, requestFullCalculation } from './patch';
import { mergeUnmodelled, textOf } from './unmodelled';
import { workbookParts } from './items-read';
import {
  axisMapFromOrigins,
  sequentialOrigins,
  type MergePlan,
  type Origin,
  type PlanSheet,
} from './plan';
import { readSources, writeMergedXlsx, type ReadSources, type WriteSources } from './rebuild';
import { recalcModel, notRecalculatedNotice, staleCells } from './recalc';
import { calibrationFor, changedFromMain } from './changed';
import {
  cellKey,
  positionKey,
  withSheets,
  type CellModel,
  type Pos,
  type TableRange,
  type Workbook,
  type WorkbookModel,
} from './types';
import { FormulaReader, reach, seesVisibility, type Reading } from './reads';
import { parseUserInput, typedFormat } from './values';
import { oneAtATime } from '../common/one-at-a-time';
import type { Package } from '../common/archive';
import { validatePackage, type PackageProblem } from '../common/validate';
import { cannotMergeYet, type WrittenVerdict } from '../common/written-faults';
import { UnsafeOutputError } from '../common/errors';

/**
 * What a written file gets wrong that Main's did not, found by the package
 * validator (common/validate.ts) in the bytes written: names and rules left
 * at #REF! because the cells they named were deleted, which Excel shows so and
 * a person is told of; and any fault Excel would repair on opening, which is
 * named rather than passed over.
 */
const problemKey = (problem: PackageProblem): string => `${problem.where}\u0000${problem.message}`;

export function writtenNotices(main: Package, written: Buffer, limits: Limits): string[] {
  return writtenProblems([main], written, limits).notices;
}

/**
 * `writtenNotices` against every file written from, and apart from them the
 * faults Excel would repair (`faults`), which no written file may have.
 */
function writtenProblems(
  inputs: Package[],
  written: Buffer,
  limits: Limits,
): { notices: string[]; faults: string[] } {
  const key = problemKey;
  let writtenPackage: Package;
  // what writing left behind goes before the written file is read again
  collectGarbage();
  try {
    writtenPackage = readWorkbook(written, limits);
  } catch (error) {
    // a write can grow a file past a limit its input was just within (text escaped, rows added)
    if (!(error instanceof EngineLimitError)) throw error;
    return {
      notices: [
        `The written file is over the engine’s limits, so it was not checked for what Excel would repair, and the engine will not read it again: ${error.message}`,
      ],
      faults: [],
    };
  }
  // the cell checks too: they read each sheet once, in about the time parsing it takes; the
  // inputs only when the written file shows a problem, to leave out the ones it already had
  const shown = validatePackage(writtenPackage, { cells: true });
  const before = new Set(
    shown.length ? inputs.flatMap((input) => validatePackage(input, { cells: true }).map(key)) : [],
  );
  const found = shown.filter((problem) => !before.has(key(problem)));
  const notices: string[] = [];
  const names = found.filter((problem) => problem.kind === 'ref' && problem.name !== undefined);
  if (names.length)
    notices.push(
      `${names.length === 1 ? '1 name refers' : `${names.length} names refer`} to cells that were deleted, and ${names.length === 1 ? 'shows' : 'show'} #REF!: ${listText(names.map((problem) => problem.name ?? ''))}.`,
    );
  // charts, sparklines and pivot tables, each counted once over the file
  const items = { chart: 0, sparkline: 0, pivot: 0 };
  for (const problem of found) if (problem.kind === 'ref' && problem.item) items[problem.item]++;
  const ITEM_WORDS = {
    chart: ['chart', 'charts'],
    sparkline: ['sparkline', 'sparklines'],
    pivot: ['pivot table', 'pivot tables'],
  } as const;
  for (const item of ['chart', 'sparkline', 'pivot'] as const) {
    const count = items[item];
    if (count)
      notices.push(
        `${count === 1 ? `1 ${ITEM_WORDS[item][0]}` : `${count} ${ITEM_WORDS[item][1]}`} ${count === 1 ? 'refers' : 'refer'} to cells that were deleted, and ${count === 1 ? 'shows' : 'show'} #REF!.`,
      );
  }
  const rules = new Map<string, number>();
  const formulas = new Map<string, number>();
  for (const problem of found)
    if (problem.kind === 'ref' && problem.name === undefined && !problem.item) {
      const counts = problem.cell ? formulas : rules;
      counts.set(problem.where, (counts.get(problem.where) ?? 0) + 1);
    }
  for (const [sheet, count] of formulas)
    notices.push(
      `${count === 1 ? '1 formula' : `${count} formulas`} on ${quoteSheetName(sheet)} ${count === 1 ? 'refers' : 'refer'} to cells that were deleted, and ${count === 1 ? 'shows' : 'show'} #REF!.`,
    );
  for (const [sheet, count] of rules)
    notices.push(
      `${count === 1 ? '1 rule' : `${count} rules`} on ${quoteSheetName(sheet)} ${count === 1 ? 'refers' : 'refer'} to cells that were deleted, and ${count === 1 ? 'shows' : 'show'} #REF!.`,
    );
  const faults = found
    .filter((problem) => problem.kind === 'package')
    .map((problem) => `${problem.where}: ${problem.message}`);
  if (faults.length) notices.push(`Excel may repair this file on opening: ${listText(faults)}.`);
  return { notices, faults };
}

/**
 * Holds a written file to the validator: a fault none of the files it was
 * written from had fails a merge's self-check (it goes into `found`, the
 * merge's verdict on the file), and refuses an edit.
 */
function checked(
  read: ReadSources,
  buffer: Buffer,
  limits: Limits,
  found: WrittenVerdict | undefined,
  /** the change that sent a merge to the rebuild, for the words of a refusal */
  change?: string,
  /** why the patch writer could not write it, for an edit's refusal */
  reason?: string,
): string[] {
  const inputs = [read.main, read.base, read.branch].filter(
    (input): input is Package => input !== undefined,
  );
  const { notices, faults } = writtenProblems(inputs, buffer, limits);
  if (faults.length) {
    if (!read.base || !read.branch) throw new UnsafeOutputError(faults, undefined, reason);
    if (found) {
      found.faults.push(...faults);
      if (change) found.wayThrough = cannotMergeYet(change);
    }
  }
  return notices;
}

/**
 * A merge's three-way decision for what the engine does not model
 * (unmodelled.ts): the draft's changes carried, and what could not be named.
 * Nothing to do for an edit, which has no draft.
 */
async function unmodelled(
  read: ReadSources,
  buffer: Buffer,
  writer: 'patch' | 'rebuild',
  touched: readonly string[],
  plan: MergePlan,
  limits: Limits,
): Promise<{
  buffer: Buffer;
  notices: string[];
  unmerged: string[];
  touched: string[];
  calculationChanged?: true;
}> {
  if (!read.base || !read.branch) return { buffer, notices: [], unmerged: [], touched: [] };
  const out = await mergeUnmodelled({
    base: read.base,
    main: read.main,
    draft: read.branch,
    written: buffer,
    writer,
    touched,
    plan,
    limits,
  });
  const notices = out.unmerged.length
    ? [
        `Not everything the draft changed outside the cells is in the merged file: ${out.unmerged.join(' ')}`,
      ]
    : [];
  return {
    buffer: out.buffer,
    notices,
    unmerged: out.unmerged,
    touched: out.touchedParts,
    ...(out.calculationChanged ? { calculationChanged: out.calculationChanged } : {}),
  };
}

/** The rows each sheet of a package hides, by the sheet's name lower-cased. */
function hiddenRowsOf(pkg: Package, limits: Limits): Map<string, Set<number>> {
  const out = new Map<string, Set<number>>();
  for (const [name, path] of workbookParts(pkg, limits)?.sheets ?? []) {
    const rows = hiddenRows(textOf(pkg, path) ?? '');
    if (rows.size) out.set(name.toLowerCase(), rows);
  }
  return out;
}

/** The rows a sheet part hides. */
function hiddenRows(xml: string): Set<number> {
  const out = new Set<number>();
  for (const [r, settings] of rowSettings(xml))
    // settings in the form `name=value`, sorted (row-attributes.ts)
    if (/(?:^| )hidden=(?:1|true)(?: |$)/.test(settings)) out.add(r);
  return out;
}

/**
 * The formulas whose value hangs on rows the merge hid or showed (a row's
 * `hidden` in the written file is not Main's): SUBTOTAL and AGGREGATE over
 * them, which the engine computes as if every row showed, a formula whose
 * reads are unknown, and every formula reading one of those, to a fixed point
 * (reads.ts `reach`). In the written file's coordinates, as
 * `notRecalculated` names cells.
 */
async function visibilityFed(
  model: WorkbookModel,
  plan: MergePlan,
  main: Package,
  written: Buffer,
  limits: Limits,
): Promise<string[]> {
  const reader = new FormulaReader(model);
  const seeing: Array<{ pos: Pos; reading: Reading | null }> = [];
  for (const sheet of model.sheets)
    for (const cell of Object.values(sheet.cells)) {
      if (!cell.formula) continue;
      const reading = reader.read(sheet.name, cell.formula, cell);
      if (seesVisibility(reading))
        seeing.push({ pos: { sheet: sheet.name, r: cell.r, c: cell.c }, reading });
    }
  if (!seeing.length) return [];
  const [was, now] = await Promise.all([openPackage(main, limits), openPackage(written, limits)]);
  if (!was || !now) return [];
  const changed = new Map<string, Set<number>>();
  for (const planSheet of plan.sheets) {
    const nowPath = now.sheetPaths.get(planSheet.name);
    if (!nowPath) continue;
    const hiddenNow = hiddenRows(await partText(now.zip, nowPath));
    const wasPath = planSheet.mainName ? was.sheetPaths.get(planSheet.mainName) : undefined;
    const hiddenWas = wasPath ? hiddenRows(await partText(was.zip, wasPath)) : new Set<number>();
    const rows = new Set<number>();
    for (const r of hiddenNow) {
      const mainRow = planSheet.rows[r - 1]?.main;
      if (mainRow === undefined || !hiddenWas.has(mainRow)) rows.add(r);
    }
    planSheet.rows.forEach((origin, i) => {
      if (origin.main !== undefined && hiddenWas.has(origin.main) && !hiddenNow.has(i + 1))
        rows.add(i + 1);
    });
    if (rows.size) changed.set(planSheet.name.toLowerCase(), rows);
  }
  if (!changed.size) return [];
  const starts = seeing
    .filter(
      ({ reading }) =>
        !reading ||
        reading.areas.some((area) => {
          const rows = changed.get(area.sheet);
          return !!rows && [...rows].some((r) => r >= area.r1 && r <= area.r2);
        }),
    )
    .map(({ pos }) => pos);
  if (!starts.length) return [];
  const reached = reach(model, starts, undefined, reader);
  const out: string[] = [];
  for (const sheet of model.sheets)
    for (const cell of Object.values(sheet.cells))
      if (cell.formula && reached.has(positionKey(sheet.name, cell.r, cell.c)))
        out.push(`${quoteSheetName(sheet.name)}!${toA1(cell.r, cell.c)}`);
  return out;
}

/** The written file asking Excel to recalculate on opening. */
async function withFullCalculation(written: Buffer, limits: Limits): Promise<Buffer> {
  const pkg = await openPackage(written, limits);
  if (!pkg) return written;
  const xml = await partText(pkg.zip, pkg.workbookPath);
  pkg.zip.file(pkg.workbookPath, requestFullCalculation(xml, limits.depth));
  return pkg.verified.write(pkg.zip);
}

/** After the parts it lost are named (or found to be none): what a rebuild can still change. */
const REBUILD_WARNING = 'Some formatting may differ: check the written file in Excel.';

/**
 * Tiered writer: patch Main's original package when possible (lossless for
 * everything not edited), otherwise rebuild with ExcelJS and say so.
 */
export async function writeXlsxTiered(
  model: WorkbookModel,
  plan: MergePlan,
  sources: WriteSources | ReadSources,
  limits: Limits,
  mainModel?: WorkbookModel,
  /** the file written from, as the notice naming lost parts calls it */
  source = 'Main’s file',
  /** the draft as a model: the patch writer brings in a sheet it added only with it */
  branchModel?: WorkbookModel,
  /**
   * a merge's verdict on the file it writes, filled in here: what it could not
   * merge, and faults Excel would repair (the merge result keeps it with the file)
   */
  found?: WrittenVerdict,
): Promise<WriteOutcome> {
  // never write a file this app would refuse to read: a merge's output stays within the limits its inputs met
  checkLimit(
    limits,
    'cells',
    model.sheets.reduce((n, sheet) => n + Object.keys(sheet.cells).length, 0),
  );
  // each file is read and checked once, here, and its package handed to both writers
  const read = readSources(sources, limits);
  const main = mainModel ?? (await modelOf(read.main, limits));
  const patched = await patchXlsx({
    main: read.main,
    branch: read.branch,
    mainModel: main,
    model,
    plan,
    limits,
    branchModel,
  });
  // formulas written with Excel's value, not recalculated: a stored file read again cannot tell
  const stale = staleCells(model).map(
    (pos) => `${quoteSheetName(pos.sheet)}!${toA1(pos.r, pos.c)}`,
  );
  /**
   * The merged file, and the formulas not recalculated: with those over rows
   * the merge hid or showed, and every formula when the draft's precision or
   * iteration settings were carried (the engine computes neither).
   */
  const settled = async (
    buffer: Buffer,
    calculationChanged?: true,
  ): Promise<{ buffer: Buffer; notRecalculated?: string[] }> => {
    const affected = calculationChanged
      ? model.sheets.flatMap((sheet) =>
          Object.values(sheet.cells)
            .filter((cell) => cell.formula)
            .map((cell) => `${quoteSheetName(sheet.name)}!${toA1(cell.r, cell.c)}`),
        )
      : read.base
        ? await visibilityFed(model, plan, read.main, buffer, limits)
        : [];
    const staleSet = new Set(stale);
    const hidden = affected.filter((cell) => !staleSet.has(cell));
    const all = [...stale, ...hidden];
    return {
      buffer: hidden.length ? await withFullCalculation(buffer, limits) : buffer,
      ...(all.length ? { notRecalculated: all } : {}),
    };
  };
  if (patched.ok) {
    // names, notes, rules and hidden sheets: Main's stand unless the model's differ, or a sheet was
    // added or removed (a name may read it, and sheets are counted by place)
    const sameSheets =
      plan.sheets.length === main.sheets.length &&
      plan.sheets.every((planSheet) => planSheet.kind !== 'branch');
    const items =
      sameSheets && patchKeepsItems(model, plan, main)
        ? { buffer: patched.buffer, notices: [] }
        : await writeItems(patched.buffer, model, limits);
    const whole = await unmodelled(read, items.buffer, 'patch', patched.touched, plan, limits);
    found?.unmerged.push(...whole.unmerged);
    const { buffer, ...notRecalculated } = await settled(whole.buffer, whole.calculationChanged);
    return {
      buffer,
      writer: 'patch',
      notices: [
        ...patched.notices,
        ...items.notices,
        ...whole.notices,
        ...checked(read, whole.buffer, limits, found),
      ],
      restructured: patched.restructured,
      touched: [...new Set([...patched.touched, ...whole.touched])],
      ...(patched.lost.length || whole.unmerged.length
        ? { lost: [...patched.lost, ...whole.unmerged] }
        : {}),
      ...notRecalculated,
    };
  }
  // the rebuild writes items its own way: put them right
  const items = await writeItems(await writeMergedXlsx(model, plan, read, limits), model, limits);
  const whole = await unmodelled(read, items.buffer, 'rebuild', [], plan, limits);
  found?.unmerged.push(...whole.unmerged);
  const { buffer, ...notRecalculated } = await settled(whole.buffer, whole.calculationChanged);
  // the rebuild keeps only what ExcelJS models: name every part it dropped
  // a sheet the merge or edit deleted takes what only it holds with it: that is not lost
  const kept = new Set(plan.sheets.map((sheet) => sheet.mainName));
  const deleted = new Set(main.sheets.map((sheet) => sheet.name).filter((name) => !kept.has(name)));
  const lost = lostParts(
    inventory(read.main, limits, deleted),
    inventory(readWorkbook(buffer, limits), limits),
  );
  // ExcelJS draws each note's box itself, beside its cell: Main's sizes and places go
  if ([...read.main.names].some((name) => /^xl\/comments[^/]*\.xml$/i.test(name)))
    lost.push(NOTE_BOXES);
  const lostNotice = lost.length
    ? `It does not have ${listText(lost)} that ${source} has: they are lost if this file is used.`
    : // what the inventory counts is all there; the rest (settings, formats) the check names by place
      `It keeps the charts, pivot tables, pictures, comments and macros ${source} has; anything else of ${source}’s it does not keep is listed, place by place, as not carried into the merged file.`;
  return {
    buffer,
    writer: 'rebuild',
    reason: patched.reason,
    notices: [
      `The file was rebuilt because ${patched.reason}. ${lostNotice} ${REBUILD_WARNING}`,
      ...strictNotice(read.main, readWorkbook(buffer, limits), source),
      ...items.notices,
      ...whole.notices,
      ...checked(read, buffer, limits, found, patched.change, patched.reason),
    ],
    ...(lost.length || whole.unmerged.length ? { lost: [...lost, ...whole.unmerged] } : {}),
    ...notRecalculated,
  };
}

/** What a rebuild loses of a workbook with notes. */
export const NOTE_BOXES = 'the size and place of the note boxes (each is drawn beside its cell)';

export type { CellEdit } from './edits';

type RowEdit = Extract<CellEdit, { kind: 'insertRow' | 'deleteRow' }>;

/**
 * Apply in-browser edits to a workbook file and recalculate. Cell edits are
 * applied in place; row insertions/deletions rewrite every formula in the
 * workbook the way Excel does and rebuild the affected sheet. A workbook
 * beyond the formula budget is written without recalculating
 * (`applyEditsDetailed` says so in its notices).
 */
export async function applyEdits(
  buf: Buffer,
  edits: CellEdit[],
  options?: ReadOptions,
): Promise<Buffer> {
  return oneAtATime(async () => {
    return (await applyEditsDetailed(buf, edits, options)).buffer;
  });
}

/**
 * `applyEdits`, also saying which writer wrote the file and why, and, when
 * formulas were not recalculated, why not (RECALC_SKIPPED, RECALC_TOO_MUCH_TEXT or
 * RECALC_FAILED).
 */
export async function applyEditsDetailed(
  buf: Buffer,
  edits: CellEdit[],
  options?: ReadOptions,
): Promise<WriteOutcome> {
  return oneAtATime(async () => {
    const cells = new Map(edits.map((edit) => [edit, checkCellEdit(edit)]));
    const limits = limitsOf(options);
    let current = buf;
    const notices: string[] = [];
    let writer: WriteOutcome['writer'] = 'patch';
    // why a row edit was rebuilt, and what each rebuild lost
    let reason: string | undefined;
    const lost: string[] = [];
    // the cells the last write left not recalculated (an untraceable formula is marked again by each)
    let lastStale: string[] | undefined;
    // row edits first, one at a time (each rewrites formulas)
    for (const edit of edits) {
      if (edit.kind === 'set') continue;
      const { outcome, recalcNotice } = await applyRowEdit(current, edit, limits);
      current = outcome.buffer;
      // the patch writer's own notices: what the written file says (names and rules at #REF!, faults)
      notices.push(...outcome.notices);
      if (outcome.writer === 'rebuild') {
        writer = 'rebuild';
        reason ??= outcome.reason;
        lost.push(...(outcome.lost ?? []));
      }
      lastStale = outcome.notRecalculated;
      if (recalcNotice) notices.push(recalcNotice);
    }
    // no cell typed: the row edits wrote and recalculated the file
    if (!edits.some((edit) => edit.kind === 'set'))
      return {
        buffer: current,
        writer,
        notices: unique(notices),
        ...rebuilt(reason, lost),
        ...(lastStale ? { notRecalculated: lastStale } : {}),
      };
    const pkg = readWorkbook(current, limits);
    // the reader's workbook is not kept: it is several times the model's size
    const before = await modelOf(pkg, limits);
    // one model, not two: an edit replaces a cell and never changes one, so only
    // an edited sheet needs its own map of cells, and recalculation copies what it changes
    const editedSheets = new Set(
      edits.flatMap((edit) => (edit.kind === 'set' ? [edit.sheet] : [])),
    );
    let model: Workbook = withSheets(
      before,
      before.sheets.map((sheet) =>
        editedSheets.has(sheet.name) ? { ...sheet, cells: { ...sheet.cells } } : sheet,
      ),
    );
    const typed: Pos[] = [];
    const tables = tablesOf(pkg, limits);
    // each edited sheet's array formulas, spills and data tables, read once
    const spans = new Map<string, ReturnType<typeof spanRanges>>();
    for (const edit of edits) {
      if (edit.kind !== 'set') continue;
      const sheet = model.sheets.find((candidate) => candidate.name === edit.sheet);
      if (!sheet) throw noSuchSheet(edit);
      const { r, c } = must(cells.get(edit), 'a checked edit has its cell');
      const covered = coveredByMerge(edit, { r, c }, sheet.merges);
      if (covered) throw covered;
      if (!spans.has(sheet.name)) spans.set(sheet.name, spanRanges(sheet));
      const inside = insideSpan(edit, { r, c }, spans.get(sheet.name) ?? []);
      if (inside) throw inside;
      const header = headerAt(tables.get(sheet.name), r, c);
      const parsed = parseUserInput(edit.input);
      if (parsed.refused) throw ambiguousDate(edit, parsed.refused);
      if (parsed.cut)
        notices.push(
          `${quoteSheetName(sheet.name)}!${toA1(r, c)}: Excel keeps 15 significant digits of a number, so ${edit.input.trim()} is stored as ${parsed.cut}.`,
        );
      if (header && (parsed.formula !== undefined || String(parsed.value ?? '') !== header.column))
        throw renamesTableColumn(edit, header);
      typed.push({ sheet: sheet.name, r, c });
      const key = cellKey(r, c);
      const previous = sheet.cells[key];
      if (!parsed.formula && (parsed.value === null || parsed.value === '')) {
        delete sheet.cells[key];
        continue;
      }
      sheet.cells[key] = {
        r,
        c,
        formula: parsed.formula,
        value: parsed.value,
        // a new cell takes the format of the one above, as the writer gives it its style
        numFmt: typedFormat(
          parsed.value,
          previous ? previous.numFmt : sheet.cells[cellKey(r - 1, c)]?.numFmt,
          parsed.format,
        ),
        styleKey: previous?.styleKey,
      };
      sheet.rowCount = Math.max(sheet.rowCount, r);
      sheet.colCount = Math.max(sheet.colCount, c);
    }
    // only what the typed cells feed is recalculated: Excel's values stand for the rest
    const recalculated = recalcModel(model, {
      changed: typed,
      hiddenRows: hiddenRowsOf(pkg, limits),
      calibration: {
        model: before,
        origin(sheet, r, c, formula) {
          const was = before.sheets.find((candidate) => candidate.name === sheet);
          if (!was) return undefined;
          if (formula !== undefined && was.cells[cellKey(r, c)]?.formula !== formula)
            return undefined;
          return { sheet, r, c };
        },
      },
    });
    // a typed formula whose value spills cannot be stored without Excel's dynamic-array data
    for (const pos of recalculated.spilled ?? []) {
      const edit = edits.find(
        (candidate) =>
          candidate.kind === 'set' &&
          candidate.sheet === pos.sheet &&
          cells.get(candidate)?.r === pos.r &&
          cells.get(candidate)?.c === pos.c,
      );
      if (edit && edit.kind === 'set') throw spillsTyped(edit);
    }
    model = recalculated.model;
    if (recalculated.notice) notices.push(recalculated.notice);
    if (recalculated.stale) notices.push(notRecalculatedNotice(recalculated.stale));
    const out = await writeXlsxTiered(
      model,
      inPlacePlan(model, before),
      { main: pkg },
      limits,
      before,
    );
    return {
      ...out,
      writer: writer === 'rebuild' ? 'rebuild' : out.writer,
      notices: unique([...notices, ...out.notices]),
      ...rebuilt(reason ?? out.reason, [...lost, ...(out.lost ?? [])]),
    };
  });
}

/**
 * A Strict Open XML file the rebuild wrote in Transitional form, the only one
 * it writes (the sixteenth review, minor 2): said, not silent.
 */
function strictNotice(
  main: { text(name: string): string | undefined },
  written: { text(name: string): string | undefined },
  source: string,
): string[] {
  if (formOfPackage(main) !== 'strict' || formOfPackage(written) === 'strict') return [];
  return [
    `${source.charAt(0).toUpperCase()}${source.slice(1)} is in Strict Open XML; the rebuilt file is in Transitional Open XML, the form the rebuild writes. Excel opens both. To keep the Strict form, save the file as Strict Open XML in Excel.`,
  ];
}

/** The rebuild fields of an outcome made of several writes: the first reason, everything lost. */
const rebuilt = (
  reason: string | undefined,
  lost: string[],
): Pick<WriteOutcome, 'reason' | 'lost'> => ({
  ...(reason ? { reason } : {}),
  ...(lost.length ? { lost } : {}),
});

/** Each notice once, in the order first said. */
const unique = (notices: string[]): string[] => [...new Set(notices)];

/** Insert or delete one row, rewriting every formula in the workbook the way Excel does. */
async function applyRowEdit(
  buf: Buffer,
  edit: RowEdit,
  limits: Limits,
): Promise<{ outcome: WriteOutcome; recalcNotice?: string }> {
  const pkg = readWorkbook(buf, limits);
  const model = await modelOf(pkg, limits);
  const target = model.sheets.find((sheet) => sheet.name === edit.sheet);
  if (!target) throw noSuchSheet(edit);
  if (edit.kind !== 'insertRow' && edit.kind !== 'deleteRow') unknownKind(edit);
  if (edit.kind === 'insertRow' && target.rowCount >= MAX_ROW) throw sheetFull(edit);
  const cut = cutByRowEdit(target, edit.kind, edit.row);
  if (cut) throw cutsSpan(edit, cut);
  const length = Math.max(target.rowCount, edit.row);
  const rows: Origin[] = [];
  for (let r = 1; r <= length; r++) {
    if (edit.kind === 'insertRow' && r === edit.row) rows.push({});
    if (edit.kind === 'deleteRow' && r === edit.row) continue;
    rows.push({ main: r });
  }
  const rowAxis = axisMapFromOrigins(rows, 'main', length);
  const lookup = (name: string): SheetTransform | undefined => {
    const sheet = model.sheets.find(
      (candidate) => candidate.name.toLowerCase() === name.toLowerCase(),
    );
    if (!sheet) return undefined;
    return {
      newName: sheet.name,
      rows: sheet === target ? rowAxis : AxisMap.identity(),
      cols: AxisMap.identity(),
    };
  };
  const plan: MergePlan = { sheets: [] };
  // the edited workbook is this one: its date system, precision and tables stand
  const out: Workbook = withSheets(model, []);
  for (const sheet of model.sheets) {
    const cells: Record<string, CellModel> = {};
    for (const cell of Object.values(sheet.cells)) {
      const newRow = sheet === target ? rowAxis.get(cell.r) : cell.r;
      if (!newRow) continue;
      const moved: CellModel = { ...cell, r: newRow };
      if (cell.formula) moved.formula = transformFormula(cell.formula, sheet.name, lookup);
      cells[cellKey(newRow, cell.c)] = moved;
    }
    const sheetRows = sheet === target ? rows : sequentialOrigins(sheet.rowCount, 'main');
    const planSheet: PlanSheet = {
      name: sheet.name,
      kind: 'main',
      mainName: sheet.name,
      rows: sheetRows,
      cols: sequentialOrigins(sheet.colCount, 'main'),
      styleFrom: {},
    };
    // a row deleted below the data still moves what lies past it (a rule, a merged range, a
    // name): the writer counts Main's rows to it, which the rows themselves cannot say
    if (sheet === target && edit.kind === 'deleteRow' && length > sheet.rowCount)
      planSheet.mainLength = length;
    if (sheet === target && edit.kind === 'insertRow') {
      // the new row takes the style of the row above it (like Excel)
      const above = edit.row > 1 ? edit.row - 1 : edit.row;
      for (let c = 1; c <= sheet.colCount; c++)
        planSheet.styleFrom[cellKey(edit.row, c)] = { side: 'main', r: above, c };
    }
    plan.sheets.push(planSheet);
    out.sheets.push({ ...sheet, rowCount: sheetRows.length, cells });
  }
  // names, notes and rules move with the rows
  placeItems(model, plan, out);
  out.tables = tablesMoved(model.tables, target.name, rowAxis);
  const recalculated = recalcModel(out, {
    changed: changedFromMain(out, plan, model),
    calibration: calibrationFor(plan, model),
  });
  const outcome = await writeXlsxTiered(
    recalculated.model,
    plan,
    { main: pkg },
    limits,
    model,
    'the file before this edit',
  );
  const recalcNotice = recalculated.stale
    ? [recalculated.notice, notRecalculatedNotice(recalculated.stale)].filter(Boolean).join(' ')
    : recalculated.notice;
  return { outcome, recalcNotice };
}

/**
 * The tables of a workbook whose sheet `sheet` had a row inserted or deleted
 * (`rows`): those on it moved and stretched with its rows, as the writer moves
 * their parts. One whose rows all go is left out, so a formula reading it is
 * not read (and is marked), never computed from where the table was.
 */
function tablesMoved(
  tables: readonly TableRange[] | undefined,
  sheet: string,
  rows: AxisMap,
): TableRange[] {
  const out: TableRange[] = [];
  for (const table of tables ?? []) {
    if (table.sheet.toLowerCase() !== sheet.toLowerCase()) {
      out.push(table);
      continue;
    }
    const r1 = rows.rangeStart(table.r1, table.r2);
    const r2 = rows.rangeEnd(table.r1, table.r2);
    if (r1 !== null && r2 !== null) out.push({ ...table, r1, r2 });
  }
  return out;
}

/** A file with its formulas recalculated, or as it was with the reason it was not. */
export interface RecalculatedFile {
  buffer: Buffer;
  /** false when the formulas were not recalculated: `buffer` is then the file given */
  recalculated: boolean;
  /**
   * RECALC_SKIPPED, RECALC_TOO_MUCH_TEXT or RECALC_FAILED when not recalculated;
   * else what the writer says, which is nothing unless it had to rebuild the file
   */
  notices: string[];
}

/** A plan that keeps every row and column of `before` where it is: `model` is the same file with cells changed. */
function inPlacePlan(model: WorkbookModel, before: WorkbookModel): MergePlan {
  return {
    sheets: model.sheets.map((sheet) => {
      const old = before.sheets.find((candidate) => candidate.name === sheet.name);
      return {
        name: sheet.name,
        kind: 'main',
        mainName: sheet.name,
        rows: sequentialOrigins(Math.max(sheet.rowCount, old?.rowCount ?? 0), 'main'),
        cols: sequentialOrigins(Math.max(sheet.colCount, old?.colCount ?? 0), 'main'),
        styleFrom: {},
      };
    }),
  };
}

/** Recalculate all formulas in a file and store the cached values (used by tests/helpers.ts). */
export async function recalcXlsx(buf: Buffer, options?: ReadOptions): Promise<Buffer> {
  return oneAtATime(async () => {
    return (await recalcXlsxDetailed(buf, options)).buffer;
  });
}

/**
 * `recalcXlsx`, saying whether it recalculated: a workbook beyond the
 * formula budget is returned as it was, with a notice. The values are written
 * as an edit is, by the patch writer: only the cells whose value changed are
 * rewritten, everything else is kept byte for byte, and Excel is asked to
 * recalculate on open when any was.
 */
export async function recalcXlsxDetailed(
  buf: Buffer,
  options?: ReadOptions,
): Promise<RecalculatedFile> {
  return oneAtATime(async () => {
    const limits = limitsOf(options);
    const pkg = readWorkbook(buf, limits);
    const before = await modelOf(pkg, limits);
    const { model, notice, stale } = recalcModel(before);
    if (notice) return { buffer: buf, recalculated: false, notices: [notice] };
    const staleNotice = stale ? [notRecalculatedNotice(stale)] : [];
    const out = await writeXlsxTiered(
      model,
      inPlacePlan(model, before),
      { main: pkg },
      limits,
      before,
    );
    return { buffer: out.buffer, recalculated: true, notices: [...staleNotice, ...out.notices] };
  });
}
