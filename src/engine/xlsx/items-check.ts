/**
 * The self-check of what a workbook holds besides its cells. Each version's
 * items are moved into the written file's layout, then every item is held to
 * the three-way rule on its own, without the merge's code: the written value
 * is the one both versions agree on, or the only side's change, or (where
 * both changed it) one of the three values a person could have chosen.
 *
 * Extended (x14) validation and conditional formats are kept as the writer
 * left them, which the writer says in a notice: a difference there is a note,
 * not residue.
 */
import {
  mapItems,
  ownLayout,
  cellLabel,
  rangeLabel,
  type Layout,
  type MappedItems,
} from './items-map';
import type { WorkbookModel } from './types';

interface Entry {
  label: string;
  value: string;
  extended?: boolean;
  /** a rule's body, by which a rule over another range is found to be the same one */
  body?: string;
}

/** Every item of a mapped version, by a key naming its kind. */
function entries(items: MappedItems): Map<string, Entry> {
  const out = new Map<string, Entry>();
  for (const [key, name] of items.names)
    out.set(`name|${key}`, { label: `the defined name ${name.label}`, value: name.text });
  for (const [key, note] of items.notes)
    out.set(`note|${key}`, {
      label: `the note on ${cellLabel(note.sheet, note.r, note.c)}`,
      value: note.text,
    });
  for (const [kind, rules, word] of [
    ['validation', items.validations, 'the data validation on'],
    ['format', items.conditionalFormats, 'the conditional format on'],
  ] as const)
    for (const [key, rule] of rules)
      out.set(`${kind}|${key}`, {
        label: `${word} ${rangeLabel(rule.sheet, rule.ref)}`,
        value: `${rule.ref} ${rule.item.sig}`,
        body: rule.item.sig,
        extended: /^<x14[\w-]*:/.test(rule.item.xml),
      });
  for (const [sheet, state] of items.states)
    out.set(`state|${sheet.toLowerCase()}`, { label: `whether “${sheet}” is shown`, value: state });
  // a filter's range, moved by the records it covers (the nineteenth review, minor 3)
  for (const [sheet, range] of items.filters)
    out.set(`filter|${sheet.toLowerCase()}`, { label: `the filter on “${sheet}”`, value: range });
  return out;
}

export interface ItemCheckInput {
  base: WorkbookModel;
  main: WorkbookModel;
  draft: WorkbookModel;
  merged: WorkbookModel;
  /** each version's sheets, rows and columns in the merged file's layout */
  layouts: { base: Layout; main: Layout; draft: Layout };
  /** each version's formula with its tables and columns as the merged file names them (renames.ts) */
  rename?: {
    base: (formula: string) => string;
    main: (formula: string) => string;
    draft: (formula: string) => string;
  };
  /**
   * each side's formula with what names a table or a table column the other
   * side deleted as #REF!, as the merge breaks an item a side wrote over it
   * (items-merge.ts `breakRemoved`): the merged item may be the side's so
   */
  broken?: {
    main: (formula: string) => string;
    draft: (formula: string) => string;
  };
  /** the items (`name|key`, `validation|key`, `format|key`) a person decided to remove */
  removedByDecision?: ReadonlySet<string>;
}

export interface ItemCheckResult {
  residue: string[];
  notes: string[];
  fromMain: number;
  fromDraft: number;
}

const upper = (text: string): string => text.charAt(0).toUpperCase() + text.slice(1);

/**
 * A version's rules keyed as the starting point's where they are the same
 * rule over another range: a rule the starting point has that this version
 * lacks, and one this version adds with the same body on the same sheet.
 */
/** The kind and sheet part of an item's key. */
const sheetOf = (key: string): string => key.split(':').slice(0, 2).join(':');

function keyedAs(base: Map<string, Entry>, version: Map<string, Entry>): Map<string, Entry> {
  const gone = [...base].filter(([key, entry]) => entry.body !== undefined && !version.has(key));
  if (!gone.length) return version;
  const out = new Map(version);
  for (const [key, entry] of version) {
    if (entry.body === undefined || base.has(key)) continue;
    const index = gone.findIndex(
      ([old, was]) => sheetOf(old) === sheetOf(key) && was.body === entry.body,
    );
    if (index < 0) continue;
    const [[old]] = gone.splice(index, 1);
    out.delete(key);
    out.set(old, entry);
  }
  return out;
}

export function checkItems(input: ItemCheckInput): ItemCheckResult {
  const base = entries(mapItems(input.base, input.layouts.base, input.rename?.base));
  const main = keyedAs(base, entries(mapItems(input.main, input.layouts.main, input.rename?.main)));
  const draft = keyedAs(
    base,
    entries(mapItems(input.draft, input.layouts.draft, input.rename?.draft)),
  );
  const written = keyedAs(base, entries(mapItems(input.merged, ownLayout(input.merged))));
  // each side's items as the merge breaks them where they name what the other side deleted
  const brokenOf = (
    model: WorkbookModel,
    layout: Layout,
    rename: ((formula: string) => string) | undefined,
    broken: ((formula: string) => string) | undefined,
  ): Map<string, Entry> | undefined =>
    broken &&
    keyedAs(
      base,
      entries(mapItems(model, layout, (formula) => broken(rename ? rename(formula) : formula))),
    );
  const mainBroken = brokenOf(
    input.main,
    input.layouts.main,
    input.rename?.main,
    input.broken?.main,
  );
  const draftBroken = brokenOf(
    input.draft,
    input.layouts.draft,
    input.rename?.draft,
    input.broken?.draft,
  );
  const result: ItemCheckResult = { residue: [], notes: [], fromMain: 0, fromDraft: 0 };
  const keys = new Set([...base.keys(), ...main.keys(), ...draft.keys(), ...written.keys()]);
  for (const key of keys) {
    const [b, m, d] = [base, main, draft].map((list) => list.get(key)?.value);
    let w = written.get(key)?.value;
    const entry = written.get(key) ?? draft.get(key) ?? main.get(key) ?? base.get(key);
    if (!entry) continue;
    // a side's item broken (#REF!) over what the other side deleted is that side's, as merged
    for (const [plain, broken] of [
      [m, mainBroken?.get(key)?.value],
      [d, draftBroken?.get(key)?.value],
    ])
      if (w !== undefined && broken !== undefined && broken !== plain && w === broken) w = plain;
    // and one a person decided to remove is their choice
    if (w === undefined && input.removedByDecision?.has(key)) continue;
    let problem: string | undefined;
    if (m === d) {
      if (w !== m) problem = `${upper(entry.label)} in the merged file differs from both versions.`;
    } else if (m === b) {
      if (w === d) result.fromDraft++;
      else problem = `The draft’s change to ${entry.label} did not arrive in the merged file.`;
    } else if (d === b) {
      if (w === m) result.fromMain++;
      else problem = `Main’s change to ${entry.label} did not arrive in the merged file.`;
    } else if (w !== m && w !== d && w !== b)
      problem = `${upper(entry.label)} in the merged file is neither version’s nor the starting point’s.`;
    if (!problem) continue;
    const extended = [base, main, draft, written].some((list) => list.get(key)?.extended);
    (extended ? result.notes : result.residue).push(problem);
  }
  return result;
}
