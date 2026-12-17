/**
 * References past Excel's grid: a row beyond 1,048,576 or a column beyond
 * XFD. Excel never writes one, and offers to repair a file that holds one,
 * so the self-check names every one the merged file holds that the starting
 * point did not (the round-18 census, F12: an inserted row moved the end of
 * `A$1:A1048576` in a defined name to 1048577, and the self-check, comparing
 * the name three ways, passed it).
 */
import { lettersToCol, MAX_COL, MAX_ROW } from './a1';
import type { WorkbookModel } from './types';

/** A formula's text less its strings and quoted sheet names, where nothing is a reference. */
const bare = (formula: string): string =>
  formula.replace(/"(?:[^"]|"")*"/g, '""').replace(/'(?:[^']|'')*'!/g, 'S!');

/** A cell reference: column letters and a row, either fixed, not part of a longer word or a call. */
const CELL = /(?<![\w.$])(\$?)([A-Za-z]{1,3})\$?(\d+)(?![\w(])/g;
/** A range of whole rows, such as `1:1048576`. */
const ROWS = /(?<![\w.$:])\$?(\d+):\$?(\d+)(?![\w(:])/g;

/**
 * The references in `text` past the grid. A cell reference counts by its row
 * at any place; by its column only as a range's end, since a defined name
 * such as `ZZZ1` is no reference.
 */
export function referencesPastGrid(text: string): string[] {
  const formula = bare(text);
  const out: string[] = [];
  for (const match of formula.matchAll(CELL)) {
    const [whole, , letters, digits] = match;
    const at = match.index;
    const inRange = formula[at - 1] === ':' || formula[at + whole.length] === ':';
    if (Number(digits) > MAX_ROW || (inRange && lettersToCol(letters.toUpperCase()) > MAX_COL))
      out.push(whole);
  }
  for (const [whole, first, last] of formula.matchAll(ROWS))
    if (Number(first) > MAX_ROW || Number(last) > MAX_ROW) out.push(whole);
  return out;
}

/** The places in a sheet's XML outside its cells that hold references: ranges and formulas. */
const SHELL_PLACES =
  /\b(?:sqref|ref)="([^"]*)"|<(?:\w+:)?(?:formula|formula1|formula2|f|sqref)\b[^>]*>([^<]*)</g;

/** Each place of `model` with a reference past the grid, as the self-check names it. */
function placesPastGrid(model: WorkbookModel): Map<string, string> {
  const out = new Map<string, string>();
  const note = (place: string, text: string) => {
    const found = referencesPastGrid(text);
    if (found.length) out.set(place, found[0]);
  };
  for (const name of model.names ?? [])
    note(
      `the defined name ${name.name}${name.scope === undefined ? '' : ` on “${name.scope}”`}`,
      name.formula,
    );
  for (const sheet of model.sheets) {
    for (const cell of Object.values(sheet.cells))
      if (cell.formula) note(`the formula in “${sheet.name}” row ${cell.r}`, cell.formula);
    for (const [rules, word] of [
      [sheet.validations, 'the data validation'],
      [sheet.conditionalFormats, 'the conditional format'],
    ] as const)
      for (const rule of rules ?? []) {
        for (const one of rule.ref.split(/\s+/)) note(`${word} on “${sheet.name}”!${one}`, one);
        for (const [, , content] of rule.xml.matchAll(SHELL_PLACES))
          if (content) note(`${word} on “${sheet.name}”!${rule.ref}`, content);
      }
    const shell = model.residue?.sheets[sheet.name]?.shell ?? '';
    for (const [, attribute, content] of shell.matchAll(SHELL_PLACES)) {
      const text = (attribute ?? content ?? '').replace(/&amp;/g, '&').replace(/&quot;/g, '"');
      // a range list is spaces between ranges
      for (const one of text.split(/\s+/))
        note(`a range on “${sheet.name}” (a filter or a rule)`, one);
    }
  }
  return out;
}

/** The self-check's sentences: each place of the merged file past the grid, unless the starting point had it so. */
export function gridResidue(base: WorkbookModel, merged: WorkbookModel): string[] {
  const before = placesPastGrid(base);
  return [...placesPastGrid(merged)]
    .filter(([place]) => !before.has(place))
    .map(
      ([place, reference]) =>
        `In the merged file, ${place} refers to ${reference}, past Excel’s last row (1,048,576) or column (XFD): Excel would repair the file.`,
    );
}
