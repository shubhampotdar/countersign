/**
 * The three-way merge of what workbooks hold besides their cells, one item at
 * a time: each version's items are moved into the merged layout, matched by
 * key, and an item takes the side that changed it. Both sides changing one
 * item differently is a conflict on that item, decided as Main unless a
 * resolution says otherwise.
 */
import { ConflictLog } from '../common/conflicts';
import type { MergeConflict } from '../types';
import {
  cellLabel,
  mapItems,
  planLayout,
  rangeLabel,
  type Layout,
  type MappedItems,
  type MappedRule,
} from './items-map';
import type { MergePlan } from './plan';
import {
  cellKey,
  type DefinedNameModel,
  type RangeItem,
  type SheetModel,
  type WorkbookModel,
} from './types';

type Version = 'base' | 'main' | 'branch';
const VERSIONS: Version[] = ['base', 'main', 'branch'];

interface Three<T> {
  base?: T;
  main?: T;
  branch?: T;
}

/** Which version an item comes from, or a conflict, by comparing what each version holds. */
function pick<T>(
  three: Three<T>,
  same: (a: T | undefined, b: T | undefined) => boolean,
): Version | 'conflict' {
  if (same(three.main, three.branch)) return 'main';
  if (same(three.base, three.main)) return 'branch';
  if (same(three.base, three.branch)) return 'main';
  return 'conflict';
}

const KIND_NAMES = {
  definedName: 'defined name',
  cellNote: 'note',
  dataValidation: 'data validation rule',
  conditionalFormat: 'conditional format',
  sheetOrder: 'sheet order',
  sheetVisibility: 'visibility',
} as const;

const conflictVersion = (text: string | undefined): { exists: boolean; text: string } => ({
  exists: text !== undefined,
  text: text ?? '',
});

const sameOrder = (a: string[], b: string[]): boolean => a.join('\n') === b.join('\n');

const describeRule = (_: string, rule: MappedRule): { label: string; sheet: string } => ({
  label: rangeLabel(rule.sheet, rule.ref),
  sheet: rule.sheet,
});

function itemConflict(
  kind: keyof typeof KIND_NAMES,
  key: string,
  label: string,
  sheet: string,
  texts: Three<string>,
): MergeConflict {
  const options = [
    { key: 'main', label: texts.main === undefined ? 'Remove it, as Main did' : 'Keep Main’s' },
    {
      key: 'branch',
      label: texts.branch === undefined ? 'Remove it, as the draft did' : 'Take the draft’s',
    },
  ];
  if (texts.base !== undefined) options.push({ key: 'base', label: 'Keep it as it was' });
  return {
    id: `item|${key}`,
    kind: 'item',
    sheet,
    location: key,
    label,
    description: `Both sides changed the ${KIND_NAMES[kind]} ${label} differently.`,
    base: conflictVersion(texts.base),
    main: conflictVersion(texts.main),
    branch: conflictVersion(texts.branch),
    options,
    allowCustom: false,
  };
}

/** Merge one keyed list; returns the chosen item of each key, by key. */
function mergeKeyed<T>(
  kind: keyof typeof KIND_NAMES,
  lists: Three<Map<string, T>>,
  text: (item: T) => string,
  describe: (key: string, item: T) => { label: string; sheet: string },
  log: ConflictLog,
): Map<string, T> {
  const keys = new Set<string>();
  for (const version of VERSIONS) for (const key of lists[version]?.keys() ?? []) keys.add(key);
  const out = new Map<string, T>();
  for (const key of keys) {
    const three: Three<T> = {
      base: lists.base?.get(key),
      main: lists.main?.get(key),
      branch: lists.branch?.get(key),
    };
    let from = pick(three, (a, b) =>
      a === undefined ? b === undefined : b !== undefined && text(a) === text(b),
    );
    if (from === 'conflict') {
      const shown = (three.main ?? three.branch ?? three.base) as T;
      const { label, sheet } = describe(key, shown);
      const texts: Three<string> = {};
      for (const version of VERSIONS) {
        const item = three[version];
        if (item !== undefined) texts[version] = text(item);
      }
      from = log.decide(itemConflict(kind, key, label, sheet, texts), 'main') as Version;
    }
    const chosen = three[from];
    if (chosen !== undefined) out.set(key, chosen);
  }
  return out;
}

/** A rule in the merged layout: `mapItems` moved its range and formulas there. */
function placedRule(rule: MappedRule, _layout: Layout): RangeItem {
  return { ...rule.item, ref: rule.ref };
}

/**
 * The common sheets' order: the draft's when Main kept the starting order,
 * Main's otherwise; a conflict when both reordered them differently.
 */
function mergeOrder(mapped: Three<MappedItems>, log: ConflictLog): string[] | undefined {
  const lists = VERSIONS.map((version) => mapped[version]?.order ?? []);
  const common = (list: string[]) =>
    list.filter((name) => lists.every((other) => other.includes(name)));
  const [base, main, branch] = lists.map(common);
  if (sameOrder(main, branch) || sameOrder(base, branch)) return undefined;
  if (sameOrder(base, main)) return branch;
  const decided = log.decide(
    itemConflict('sheetOrder', 'sheetOrder', 'Sheet order', '', {
      base: base.join(', '),
      main: main.join(', '),
      branch: branch.join(', '),
    }),
    'main',
  );
  return decided === 'branch' ? branch : decided === 'base' ? base : undefined;
}

/** Reorder the merged sheets (and the plan with them) so the common ones follow `order`, the others where they are. */
function reorder(model: WorkbookModel, plan: MergePlan, order: string[]): void {
  const slots: number[] = [];
  model.sheets.forEach((sheet, i) => {
    if (order.includes(sheet.name)) slots.push(i);
  });
  const sheets = [...model.sheets];
  const planSheets = [...plan.sheets];
  order.forEach((name, n) => {
    const from = sheets.findIndex((sheet) => sheet.name === name);
    model.sheets[slots[n]] = sheets[from];
    plan.sheets[slots[n]] = planSheets[from];
  });
}

/**
 * Merge the items of three versions into `model`, the merged workbook laid out
 * by `plan`: defined names, notes, data validation, conditional formats, how
 * each sheet is hidden and the order of the sheets. Conflicts go to `log`.
 */
/**
 * A rule one side kept but over another range (extended, narrowed) is the
 * same rule changed, not one removed and another added: its key is the base
 * rule's again, so a change the other side made to that rule meets it as a
 * conflict rather than both rules being kept. Paired by the rule's body on the
 * same sheet, each base rule at most once.
 */
function pairMovedRules(rules: Three<Map<string, MappedRule>>): void {
  const base = rules.base;
  if (!base) return;
  for (const version of ['main', 'branch'] as const) {
    const mine = rules[version];
    if (!mine) continue;
    const gone = [...base.values()].filter((rule) => !mine.has(rule.key));
    if (!gone.length) continue;
    const added = [...mine.values()].filter((rule) => !base.has(rule.key));
    for (const rule of added) {
      const index = gone.findIndex(
        (old) => old.sheet === rule.sheet && old.item.sig === rule.item.sig,
      );
      if (index < 0) continue;
      const [old] = gone.splice(index, 1);
      mine.delete(rule.key);
      mine.set(old.key, { ...rule, key: old.key });
    }
  }
}

/** A rule as compared across versions: its range and its body. */
const ruleText = (rule: MappedRule): string => `${rule.ref}\u0000${rule.item.sig}`;

export function mergeItems(
  versions: { base: WorkbookModel; main: WorkbookModel; branch: WorkbookModel },
  plan: MergePlan,
  model: WorkbookModel,
  log: ConflictLog,
): void {
  const layouts: Record<Version, Layout> = {
    base: planLayout(plan, versions.base, 'base'),
    main: planLayout(plan, versions.main, 'main'),
    branch: planLayout(plan, versions.branch, 'branch'),
  };
  const mapped: Three<MappedItems> = {};
  for (const version of VERSIONS) mapped[version] = mapItems(versions[version], layouts[version]);
  const lists = <T>(get: (items: MappedItems) => Map<string, T>): Three<Map<string, T>> => ({
    base: get(mapped.base as MappedItems),
    main: get(mapped.main as MappedItems),
    branch: get(mapped.branch as MappedItems),
  });

  const names = mergeKeyed(
    'definedName',
    lists((items) => items.names),
    (name) => name.text,
    (_, name) => ({ label: name.label, sheet: name.name.scope ?? '' }),
    log,
  );
  const order = (mapped.main?.names ? [...mapped.main.names.keys()] : []).concat(
    [...names.keys()].filter((key) => !mapped.main?.names.has(key)),
  );
  const mergedNames: DefinedNameModel[] = order.flatMap((key) => names.get(key)?.name ?? []);
  if (mergedNames.length) model.names = mergedNames;
  else delete model.names;

  const notes = mergeKeyed(
    'cellNote',
    lists((items) => items.notes),
    (note) => note.text,
    (_, note) => ({ label: cellLabel(note.sheet, note.r, note.c), sheet: note.sheet }),
    log,
  );
  // a rule's layout is that of the version it came from, found by its key in each
  const ruleFrom = (
    rules: Three<Map<string, MappedRule>>,
    key: string,
    rule: MappedRule,
  ): Layout => {
    for (const version of VERSIONS) if (rules[version]?.get(key) === rule) return layouts[version];
    return layouts.main;
  };
  const validationLists = lists((items) => items.validations);
  const formatLists = lists((items) => items.conditionalFormats);
  pairMovedRules(validationLists);
  pairMovedRules(formatLists);
  const validations = mergeKeyed('dataValidation', validationLists, ruleText, describeRule, log);
  const formats = mergeKeyed('conditionalFormat', formatLists, ruleText, describeRule, log);

  const states = mergeKeyed(
    'sheetVisibility',
    lists((items) => new Map([...items.states].map(([sheet, state]) => [sheet, { sheet, state }]))),
    (entry) => entry.state,
    (sheet) => ({ label: sheet, sheet }),
    log,
  );

  for (const sheet of model.sheets) {
    sheet.notes = undefined;
    sheet.noteAuthors = undefined;
    sheet.validations = undefined;
    sheet.conditionalFormats = undefined;
    setState(sheet, states.get(sheet.name)?.state);
  }
  const byName = new Map(model.sheets.map((sheet) => [sheet.name, sheet]));
  for (const note of notes.values()) {
    const sheet = byName.get(note.sheet);
    if (!sheet) continue;
    (sheet.notes ??= {})[cellKey(note.r, note.c)] = note.text;
    // who wrote it goes with the text, from the side the text is (eleventh review, should 3)
    if (note.author) (sheet.noteAuthors ??= {})[cellKey(note.r, note.c)] = note.author;
  }
  for (const [key, rule] of validations) {
    const sheet = byName.get(rule.sheet);
    if (sheet)
      (sheet.validations ??= []).push(placedRule(rule, ruleFrom(validationLists, key, rule)));
  }
  for (const [key, rule] of formats) {
    const sheet = byName.get(rule.sheet);
    if (sheet)
      (sheet.conditionalFormats ??= []).push(placedRule(rule, ruleFrom(formatLists, key, rule)));
  }
  for (const sheet of model.sheets) {
    if (!sheet.notes) delete sheet.notes;
    if (!sheet.noteAuthors) delete sheet.noteAuthors;
    if (!sheet.validations) delete sheet.validations;
    if (!sheet.conditionalFormats) delete sheet.conditionalFormats;
  }

  const sheetOrder = mergeOrder(mapped, log);
  if (sheetOrder) reorder(model, plan, sheetOrder);
}

function setState(sheet: SheetModel, state: string | undefined): void {
  delete sheet.state;
  delete sheet.hidden;
  if (state === 'Hidden') {
    sheet.hidden = true;
    sheet.state = 'hidden';
  } else if (state === 'Very hidden') {
    sheet.hidden = true;
    sheet.state = 'veryHidden';
  }
}

/** `model`'s items moved into `out`, the same workbook laid out by `plan` (a row inserted or deleted). */
export function placeItems(model: WorkbookModel, plan: MergePlan, out: WorkbookModel): void {
  mergeItems({ base: model, main: model, branch: model }, plan, out, new ConflictLog({}));
}
