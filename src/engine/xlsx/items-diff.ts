/**
 * Comparing what two workbooks hold besides their cells: each list of
 * `WorkbookItemChanges`. The earlier version's items are first moved into the
 * later version's layout (sheets renamed, rows and columns inserted or
 * deleted), so an item that only moved with its cells is not a change.
 */
import { plural } from '../common/text';
import type { ItemChange, WorkbookItemChanges } from '../items';
import { toA1 } from './a1';
import {
  cellLabel,
  mapItems,
  ownLayout,
  rangeLabel,
  type Layout,
  type MappedItems,
  type MappedRule,
} from './items-map';
import { diffTables } from './tables-diff';
import type { WorkbookModel } from './types';

function change<K extends ItemChange['kind']>(
  kind: K,
  key: string,
  label: string,
  before: string | null,
  after: string | null,
  extra: Partial<ItemChange<K>> = {},
): ItemChange<K> {
  const what = before === null ? 'added' : after === null ? 'removed' : 'changed';
  return { kind, key, label, change: what, before, after, ...extra };
}

/** Changes between two keyed lists, `text` saying what each item is. */
function compareKeyed<T>(
  before: Map<string, T>,
  after: Map<string, T>,
  text: (item: T) => string,
  make: (key: string, item: T, was: string | null, is: string | null) => ItemChange,
): ItemChange[] {
  const out: ItemChange[] = [];
  for (const [key, item] of after) {
    const old = before.get(key);
    if (!old) out.push(make(key, item, null, text(item)));
    else if (text(old) !== text(item)) out.push(make(key, item, text(old), text(item)));
  }
  for (const [key, item] of before)
    if (!after.has(key)) out.push(make(key, item, text(item), null));
  return out;
}

/**
 * Rules compared by key, then the ones left over paired by rule: a rule whose
 * range alone changed is one change, its range in the text on both sides.
 */
function compareRules<K extends 'dataValidation' | 'conditionalFormat'>(
  kind: K,
  before: Map<string, MappedRule>,
  after: Map<string, MappedRule>,
): ItemChange<K>[] {
  const out: ItemChange<K>[] = [];
  const goneBySig = new Map<string, MappedRule[]>();
  const removed: MappedRule[] = [];
  for (const [key, rule] of before)
    if (!after.has(key)) {
      removed.push(rule);
      const same = goneBySig.get(rule.item.sig);
      if (same) same.push(rule);
      else goneBySig.set(rule.item.sig, [rule]);
    }
  const paired = new Set<MappedRule>();
  for (const [key, rule] of after) {
    const extra = { sheet: rule.sheet, address: rule.ref };
    const label = rangeLabel(rule.sheet, rule.ref);
    const old = before.get(key);
    if (old) {
      if (old.item.sig !== rule.item.sig)
        out.push(change(kind, key, label, old.item.text, rule.item.text, extra));
      continue;
    }
    const moved = goneBySig
      .get(rule.item.sig)
      ?.find((candidate) => !paired.has(candidate) && candidate.sheet === rule.sheet);
    if (moved) {
      paired.add(moved);
      out.push(
        change(
          kind,
          key,
          label,
          `${moved.item.text} (on ${moved.ref})`,
          `${rule.item.text} (on ${rule.ref})`,
          extra,
        ),
      );
    } else out.push(change(kind, key, label, null, rule.item.text, extra));
  }
  for (const rule of removed)
    if (!paired.has(rule))
      out.push(
        change(kind, rule.key, rangeLabel(rule.sheet, rule.ref), rule.item.text, null, {
          sheet: rule.sheet,
          address: rule.ref,
        }),
      );
  return out;
}

/** The names of `list` that `other` has too, in `list`'s order. */
function inBoth(list: string[], other: string[]): string[] {
  return list.filter((name) => other.includes(name));
}

/** The order of the sheets both versions have, in each version. */
function commonOrder(before: MappedItems, after: MappedItems): [string[], string[]] {
  return [inBoth(before.order, after.order), inBoth(after.order, before.order)];
}

/** Item changes between two mapped versions, both in the same layout. */
export function compareItems(
  before: MappedItems,
  after: MappedItems,
  beforeNames: string[],
  afterNames: string[],
): Omit<WorkbookItemChanges, 'tables'> {
  const definedNames = compareKeyed(
    before.names,
    after.names,
    (name) => name.text,
    (key, name, was, is) => change('definedName', key, name.label, was, is),
  ) as ItemChange<'definedName'>[];
  const cellNotes = compareKeyed(
    before.notes,
    after.notes,
    (note) => note.text,
    (key, note, was, is) =>
      change('cellNote', key, cellLabel(note.sheet, note.r, note.c), was, is, {
        sheet: note.sheet,
        address: toA1(note.r, note.c),
      }),
  ) as ItemChange<'cellNote'>[];
  const dataValidations = compareRules('dataValidation', before.validations, after.validations);
  const conditionalFormats = compareRules(
    'conditionalFormat',
    before.conditionalFormats,
    after.conditionalFormats,
  );
  const sheetVisibility: ItemChange<'sheetVisibility'>[] = [];
  for (const [sheet, state] of after.states) {
    const was = before.states.get(sheet);
    if (was !== undefined && was !== state)
      sheetVisibility.push(
        change('sheetVisibility', `visibility:${sheet.toLowerCase()}`, sheet, was, state, {
          sheet,
        }),
      );
  }
  const [orderBefore, orderAfter] = commonOrder(before, after);
  const sheetOrder: ItemChange<'sheetOrder'>[] =
    orderBefore.join('\n') === orderAfter.join('\n')
      ? []
      : [
          change(
            'sheetOrder',
            'sheetOrder',
            'Sheet order',
            beforeNames.join(', '),
            afterNames.join(', '),
          ),
        ];
  return {
    definedNames,
    cellNotes,
    dataValidations,
    conditionalFormats,
    sheetOrder,
    sheetVisibility,
  };
}

/** Item changes from `a` to `b`, `layout` moving `a`'s sheets, rows and columns into `b`'s. */
export function diffItems(a: WorkbookModel, b: WorkbookModel, layout: Layout): WorkbookItemChanges {
  return {
    ...compareItems(
      mapItems(a, layout),
      mapItems(b, ownLayout(b)),
      a.sheets.map((sheet) => sheet.name),
      b.sheets.map((sheet) => sheet.name),
    ),
    tables: diffTables(a, b, layout),
  };
}

const ITEM_WORDS: Record<keyof WorkbookItemChanges, [string, string]> = {
  definedNames: ['defined name', 'defined names'],
  cellNotes: ['note', 'notes'],
  dataValidations: ['data validation rule', 'data validation rules'],
  conditionalFormats: ['conditional format', 'conditional formats'],
  sheetOrder: ['sheet order', 'sheet order'],
  sheetVisibility: ['sheet shown or hidden', 'sheets shown or hidden'],
  tables: ['table', 'tables'],
};

/** "2 defined names, 1 note changed; sheet order changed", or undefined when nothing changed. */
export function summarizeItems(items: WorkbookItemChanges): string | undefined {
  const parts: string[] = [];
  for (const [list, [one, many]] of Object.entries(ITEM_WORDS) as [
    keyof WorkbookItemChanges,
    [string, string],
  ][]) {
    const n = items[list].length;
    if (!n) continue;
    parts.push(list === 'sheetOrder' ? 'sheet order' : plural(n, one, many));
  }
  return parts.length ? `${parts.join(', ')} changed` : undefined;
}
