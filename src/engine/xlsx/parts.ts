/**
 * What a workbook package holds beyond its cells, counted by kind: charts,
 * pivot tables, pictures, comments, macros... The cell model cannot show
 * these, so a writer that drops one (the rebuild writer drops what ExcelJS
 * does not model) would lose it silently. Counting them in every model lets
 * the writer name what it lost and the "Nothing is lost in writing" check
 * fail for it.
 */

import type { Package } from '../common/archive';
import type { Limits } from '../common/limits';
import { XmlText } from '../common/xml-edit';
import { sheetTail, workbookParts } from './items-read';

/** A kind of part, as a person would name it (singular, plural), and the part names that are one. */
const KINDS: Array<[singular: string, plural: string, test: RegExp]> = [
  ['chart', 'charts', /^xl\/charts\/chart[^/]*\.xml$/i],
  ['pivot table', 'pivot tables', /^xl\/pivotTables\/[^/]+\.xml$/i],
  ['drawing', 'drawings', /^xl\/drawings\/drawing[^/]*\.xml$/i],
  ['picture or media file', 'pictures and media files', /^xl\/media\//i],
  ['comment part', 'comment parts', /^xl\/(comments[^/]*|threadedComments\/[^/]+)\.xml$/i],
  [
    'comment box or form control drawing',
    'comment box and form control drawings',
    /^xl\/drawings\/[^/]+\.vml$/i,
  ],
  ['Excel table', 'Excel tables', /^xl\/tables\/[^/]+\.xml$/i],
  ['macro project', 'macro projects', /^xl\/vbaProject\.bin$/i],
  ['embedded object', 'embedded objects', /^xl\/embeddings\//i],
  ['slicer', 'slicers', /^xl\/slicers\/[^/]+\.xml$/i],
  ['timeline', 'timelines', /^xl\/timelines\/[^/]+\.xml$/i],
  ['link to another workbook', 'links to other workbooks', /^xl\/externalLinks\/[^/]+\.xml$/i],
];

/** How many parts of each kind a package holds, by the kind's plural name; kinds it lacks are left out. */
export function partInventory(names: Iterable<string>): Record<string, number> {
  const counts: Record<string, number> = {};
  for (const name of names) {
    const kind = KINDS.find(([, , test]) => test.test(name));
    if (kind) counts[kind[1]] = (counts[kind[1]] ?? 0) + 1;
  }
  return counts;
}

/**
 * What lives inside a sheet that a writer can drop while keeping every part:
 * the element (by local name), whether it is in the sheet's extension list,
 * and whether only one with text counts.
 */
const SHEET_KINDS: Array<
  [singular: string, plural: string, local: string[], extended: boolean, text?: true]
> = [
  ['extended conditional format rule', 'extended conditional format rules', ['cfRule'], true],
  ['extended data validation rule', 'extended data validation rules', ['dataValidation'], true],
  ['sparkline', 'sparklines', ['sparkline'], true],
  ['hyperlink', 'hyperlinks', ['hyperlink'], false],
  [
    'print header or footer',
    'print headers and footers',
    ['oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter'],
    false,
    true,
  ],
  ['form control', 'form controls', ['control'], false],
  ['protected range', 'protected ranges', ['protectedRange'], false],
];

const SHEET_NAMES = [
  'tail',
  '*:extLst',
  ...SHEET_KINDS.flatMap(([, , locals]) => locals.map((local) => `*:${local}`)),
];

/** Keys of in-sheet counts: the kind's plural, then the sheet. */
const SHEET_KEY = '\u0000';

/**
 * How many of each kind a package holds: its parts (as `partInventory`) and,
 * sheet by sheet, what lives inside each sheet (`SHEET_KINDS`).
 */
export function inventory(pkg: Package, limits: Limits): Record<string, number> {
  const counts = partInventory(pkg.names);
  const parts = workbookParts(pkg, limits);
  for (const [sheet, path] of parts?.sheets ?? []) {
    const bytes = pkg.content(path);
    const tail = bytes && sheetTail(bytes);
    if (!tail) continue;
    const text = new XmlText(tail, SHEET_NAMES, limits.depth);
    for (const element of text.elements) {
      const local = element.name.replace(/^.*:/, '');
      const kind = SHEET_KINDS.find(([, , locals]) => locals.includes(local));
      if (!kind) continue;
      let extended = false;
      for (let parent = element.parent; parent; parent = parent.parent)
        if (/(^|:)extLst$/.test(parent.name)) extended = true;
      if (extended !== kind[3]) continue;
      if (kind[4] && !text.textOf(element)?.trim()) continue;
      const key = `${kind[1]}${SHEET_KEY}${sheet}`;
      counts[key] = (counts[key] ?? 0) + 1;
    }
  }
  return counts;
}

/** "2 charts", "1 pivot table". */
function countText(plural: string, count: number): string {
  const kind = [...KINDS, ...SHEET_KINDS].find(([, other]) => other === plural);
  return `${count} ${count === 1 && kind ? kind[0] : plural}`;
}

/**
 * What `before` holds that `after` has fewer of, as "2 charts", "1 pivot
 * table", "3 hyperlinks on “Data”"; empty when nothing.
 */
export function lostParts(before: Record<string, number>, after: Record<string, number>): string[] {
  const lost = KINDS.flatMap(([, plural]) => {
    const missing = (before[plural] ?? 0) - (after[plural] ?? 0);
    return missing > 0 ? [countText(plural, missing)] : [];
  });
  for (const [, plural] of SHEET_KINDS)
    for (const [key, count] of Object.entries(before)) {
      const [kind, sheet] = key.split(SHEET_KEY);
      if (kind !== plural || sheet === undefined) continue;
      const missing = count - (after[key] ?? 0);
      if (missing > 0) lost.push(`${countText(plural, missing)} on “${sheet}”`);
    }
  return lost;
}

/** "a, b and c". */
export function listText(items: string[]): string {
  return items.length < 2
    ? (items[0] ?? '')
    : `${items.slice(0, -1).join(', ')} and ${items[items.length - 1]}`;
}
