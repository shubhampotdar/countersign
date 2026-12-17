/**
 * A workbook's items (defined names, notes, data validation, conditional
 * formats, sheet states and order) moved into another layout: the later
 * version's, for a diff, or the merged workbook's, for a merge. Each item gets
 * a key that is the same in every version mapped into the same layout, so
 * comparing versions is comparing keys.
 */
import { escapeXml } from '../common/xml';
import { XmlText } from '../common/xml-edit';
import { colToLetters, MAX_COL, MAX_ROW, parseRange, quoteSheetName, toA1 } from './a1';
import { ruleSig } from './items-read';
import { AxisMap, transformFormula, type SheetTransform } from './formula';
import {
  axisMapFromOrigins,
  sourceSheetName,
  type MergePlan,
  type Origin,
  type SourceSide,
} from './plan';
import type { DefinedNameModel, RangeItem, SheetModel, WorkbookModel } from './types';
import { shiftRuleFormula } from './shift-refs';
import { recordRows, recordsFormula } from './range-records';

/** Where a sheet of the version mapped went: its name and rows and columns there; undefined if it is not there. */
export type Layout = (sheetName: string) => SheetTransform | undefined;

/** The layout a version is already in. */
export function ownLayout(model: WorkbookModel): Layout {
  const names = new Map(model.sheets.map((sheet) => [sheet.name.toLowerCase(), sheet.name]));
  return (name) => {
    const own = names.get(name.toLowerCase());
    return own === undefined
      ? undefined
      : { newName: own, rows: IDENTITY.rows, cols: IDENTITY.cols };
  };
}

const IDENTITY = { rows: AxisMap.identity(), cols: AxisMap.identity() };

export interface MappedName {
  key: string;
  label: string;
  text: string;
  name: DefinedNameModel;
}

export interface MappedNote {
  key: string;
  sheet: string;
  r: number;
  c: number;
  text: string;
  /** who wrote it, where its file says: it goes with the text */
  author?: string;
  /** where it is in its own version */
  from: { sheet: string; r: number; c: number };
}

export interface MappedRule {
  key: string;
  sheet: string;
  /** the ref in the target layout */
  ref: string;
  item: RangeItem;
  /** its sheet in its own version */
  fromSheet: string;
}

export interface MappedItems {
  names: Map<string, MappedName>;
  notes: Map<string, MappedNote>;
  validations: Map<string, MappedRule>;
  conditionalFormats: Map<string, MappedRule>;
  /** target sheet name -> "Visible" | "Hidden" | "Very hidden" */
  states: Map<string, string>;
  /** target sheet name -> its filter's range there ("#REF!" when none of it survives) */
  filters: Map<string, string>;
  /** the version's sheets that are in the target layout, by their names there, in the version's order */
  order: string[];
}

export function stateText(sheet: SheetModel): string {
  if (sheet.state === 'veryHidden') return 'Very hidden';
  return sheet.hidden || sheet.state === 'hidden' ? 'Hidden' : 'Visible';
}

/** "Print area" from "_xlnm.Print_Area"; other names as written. */
function nameLabel(name: DefinedNameModel, scope: string | undefined): string {
  const shown = name.name.startsWith('_xlnm.')
    ? name.name
        .slice(6)
        .replace(/_/g, ' ')
        .trim()
        .replace(/^./, (first) => first.toUpperCase())
    : name.name;
  return scope ? `${shown} (${scope})` : shown;
}

export function nameText(name: DefinedNameModel): string {
  return `=${name.formula}${name.hidden ? ' (hidden)' : ''}`;
}

/** A range moved into the layout; null when none of it is left. */
function mapRange(range: string, transform: SheetTransform): string | null {
  let bounds: { r1: number; c1: number; r2: number; c2: number };
  try {
    bounds = parseRange(range);
  } catch {
    return range;
  }
  let r1 = transform.rows.rangeStart(bounds.r1, bounds.r2);
  const c1 = transform.cols.rangeStart(bounds.c1, bounds.c2);
  // each axis carried through added lines within the other's span (formula.ts AxisMap.rangeEnd)
  const plainR2 = transform.rows.rangeEnd(bounds.r1, bounds.r2);
  const plainC2 = transform.cols.rangeEnd(bounds.c1, bounds.c2);
  let r2 =
    c1 === null || plainC2 === null
      ? plainR2
      : transform.rows.rangeEnd(bounds.r1, bounds.r2, [c1, plainC2]);
  // a range of rows covers the records it covered, wherever a sort or a move put them (the
  // eighteenth review, must 3): every version's range lands on the same records
  if (bounds.r2 > bounds.r1) {
    const rows = recordRows(
      transform.rows,
      bounds.r1,
      bounds.r2,
      r1 === null || r2 === null ? null : [r1, r2],
    );
    if (rows) [r1, r2] = rows;
  }
  const c2 =
    r1 === null || plainR2 === null
      ? plainC2
      : transform.cols.rangeEnd(bounds.c1, bounds.c2, [r1, plainR2]);
  if (r1 === null || r2 === null || c1 === null || c2 === null) return null;
  // held to Excel's grid (the nineteenth review, must 2): a range to the last row or column
  // stays there, an end pushed past is clipped, a start pushed off leaves nothing
  r2 = bounds.r2 >= MAX_ROW ? MAX_ROW : Math.min(r2, MAX_ROW);
  const c2Held = bounds.c2 >= MAX_COL ? MAX_COL : Math.min(c2, MAX_COL);
  if (r1 > MAX_ROW || c1 > MAX_COL) return null;
  const start = toA1(r1, c1);
  const end = toA1(r2, c2Held);
  return start === end ? start : `${start}:${end}`;
}

/** An sqref moved into the layout; null when none of it is left. */
export function mapRef(ref: string, transform: SheetTransform): string | null {
  const ranges = ref
    .split(' ')
    .filter(Boolean)
    .flatMap((range) => mapRange(range, transform) ?? []);
  return ranges.length ? ranges.join(' ') : null;
}

/** "'My sheet'!B4" */
export const cellLabel = (sheet: string, r: number, c: number): string =>
  `${quoteSheetName(sheet)}!${colToLetters(c)}${r}`;

export const rangeLabel = (sheet: string, ref: string): string =>
  `${quoteSheetName(sheet)}!${ref.replace(/ /g, ', ')}`;

/** Keys of rules over the same ref are numbered in order, so two rules over one range stay apart. */
function ruleKeys(kind: string, sheet: string, refs: string[]): string[] {
  const seen = new Map<string, number>();
  return refs.map((ref) => {
    const n = seen.get(ref) ?? 0;
    seen.set(ref, n + 1);
    return `${kind}:${sheet.toLowerCase()}:${ref}#${n}`;
  });
}

const FORMULA_ELEMENTS = ['*:formula', '*:formula1', '*:formula2', '*:f'];

/**
 * A rule with its range and formulas moved into the target layout, as Excel
 * moves them with their rows: its text says the moved formulas too.
 */
function movedRule(
  item: RangeItem,
  fromSheet: string,
  ref: string,
  layout: Layout,
  rename: (formula: string) => string,
): RangeItem {
  const part = new XmlText(item.xml, [...FORMULA_ELEMENTS, '*:cfvo']);
  let text = item.text;
  // a threshold given as a reference or formula moves too, as the writer moves it (shift-refs.ts)
  const thresholds = part.named('*:cfvo').flatMap((element) => {
    const value = part.attribute(element, 'val');
    if (value === undefined || !/[A-Za-z]/.test(value)) return [];
    const moved = rename(transformFormula(value, fromSheet, layout));
    return moved === value ? [] : [part.setAttribute(element, 'val', moved)];
  });
  const splices = FORMULA_ELEMENTS.flatMap((name) => part.named(name)).flatMap((element) => {
    const formula = part.textOf(element);
    if (formula === null) return [];
    // re-based on the rule's new first cell when its old one was deleted, as Excel does
    const moved = rename(
      shiftRuleFormula(formula, item.ref, fromSheet, (written, own) =>
        transformFormula(written, own, layout),
      ),
    );
    if (moved === formula) return [];
    text = text.replace(formula, moved);
    return [{ from: element.openEnd, to: element.closeStart, text: escapeXml(moved) }];
  });
  for (const threshold of thresholds) splices.push(threshold);
  if (!splices.length) return { ...item, ref };
  const xml = part.spliced(splices);
  return { ...item, ref, xml, text, sig: ruleSig(xml, item.dxfs) };
}

function mapRules(
  kind: string,
  sheet: SheetModel,
  target: string,
  transform: SheetTransform,
  layout: Layout,
  items: RangeItem[] | undefined,
  into: Map<string, MappedRule>,
  rename: (formula: string) => string,
): void {
  if (!items) return;
  const mapped = items.flatMap((item) => {
    const ref = mapRef(item.ref, transform);
    return ref === null ? [] : [{ item: movedRule(item, sheet.name, ref, layout, rename), ref }];
  });
  const keys = ruleKeys(
    kind,
    target,
    mapped.map((rule) => rule.ref),
  );
  mapped.forEach(({ item, ref }, i) =>
    into.set(keys[i], { key: keys[i], sheet: target, ref, item, fromSheet: sheet.name }),
  );
}

const unrenamed = (formula: string): string => formula;

/**
 * A version's items in the target layout, their formulas naming tables and
 * table columns as the merged workbook names them (`rename`, renames.ts), as
 * the version's cells do.
 */
export function mapItems(
  model: WorkbookModel,
  layout: Layout,
  rename: (formula: string) => string = unrenamed,
): MappedItems {
  const out: MappedItems = {
    names: new Map(),
    notes: new Map(),
    validations: new Map(),
    conditionalFormats: new Map(),
    states: new Map(),
    filters: new Map(),
    order: [],
  };
  for (const name of model.names ?? []) {
    let scope: string | undefined;
    if (name.scope !== undefined) {
      const moved = layout(name.scope)?.newName;
      if (!moved) continue;
      scope = moved;
    }
    const firstSheet = model.sheets[0]?.name ?? '';
    // a name's ranges cover the records they covered (must 3)
    const formula = rename(recordsFormula(name.formula, name.scope ?? firstSheet, layout));
    const mapped: DefinedNameModel = { ...name, formula };
    if (scope === undefined) delete mapped.scope;
    else mapped.scope = scope;
    const key = `name:${(scope ?? '').toLowerCase()}:${name.name.toLowerCase()}`;
    out.names.set(key, {
      key,
      label: nameLabel(name, scope),
      text: nameText(mapped),
      name: mapped,
    });
  }
  for (const sheet of model.sheets) {
    const transform = layout(sheet.name);
    const target = transform?.newName;
    if (!transform || !target) continue;
    out.order.push(target);
    out.states.set(target, stateText(sheet));
    // the sheet's filter, as the package holds it, over the records it covered (minor 3)
    const filter = /<(?:\w+:)?autoFilter\b[^>]*\bref="([^"]+)"/.exec(
      model.residue?.sheets[sheet.name]?.shell ?? '',
    )?.[1];
    if (filter) out.filters.set(target, mapRange(filter, transform) ?? '#REF!');
    for (const [cell, text] of Object.entries(sheet.notes ?? {})) {
      const [r, c] = cell.split(':').map(Number);
      const row = transform.rows.get(r);
      const col = transform.cols.get(c);
      if (row === null || col === null) continue;
      const key = `note:${target.toLowerCase()}:${row}:${col}`;
      out.notes.set(key, {
        key,
        sheet: target,
        r: row,
        c: col,
        text,
        ...(sheet.noteAuthors?.[cell] ? { author: sheet.noteAuthors[cell] } : {}),
        from: { sheet: sheet.name, r, c },
      });
    }
    mapRules(
      'validation',
      sheet,
      target,
      transform,
      layout,
      sheet.validations,
      out.validations,
      rename,
    );
    mapRules(
      'format',
      sheet,
      target,
      transform,
      layout,
      sheet.conditionalFormats,
      out.conditionalFormats,
      rename,
    );
  }
  return out;
}

/** How long a side's sheet is along an axis the plan maps. */
function lengthOn(origins: Origin[], side: SourceSide, count: number): number {
  return origins.reduce((last, origin) => Math.max(last, origin[side] ?? 0), count);
}

/**
 * Where each of a side's sheets went in a merge: its name in the result and
 * where its rows and columns are; a sheet the result does not have maps to no
 * name, so references to it become #REF!.
 */
export function planLayout(plan: MergePlan, model: WorkbookModel, side: SourceSide): Layout {
  const transforms = new Map<string, SheetTransform>();
  for (const sheet of model.sheets)
    transforms.set(sheet.name.toLowerCase(), {
      newName: null,
      rows: IDENTITY.rows,
      cols: IDENTITY.cols,
    });
  for (const planSheet of plan.sheets) {
    const name = sourceSheetName(planSheet, side);
    const sheet =
      name === undefined ? undefined : model.sheets.find((candidate) => candidate.name === name);
    if (!sheet) continue;
    transforms.set(sheet.name.toLowerCase(), {
      newName: planSheet.name,
      rows: axisMapFromOrigins(
        planSheet.rows,
        side,
        lengthOn(planSheet.rows, side, sheet.rowCount),
      ),
      cols: axisMapFromOrigins(
        planSheet.cols,
        side,
        lengthOn(planSheet.cols, side, sheet.colCount),
      ),
    });
  }
  return (name) => transforms.get(name.toLowerCase());
}
