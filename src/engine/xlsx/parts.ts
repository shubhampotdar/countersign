/**
 * What a workbook package holds beyond its cells, counted by kind: charts,
 * pivot tables, pictures, comments, macros... The cell model cannot show
 * these, so a writer that drops one (the rebuild writer drops what ExcelJS
 * does not model) would lose it silently. Counting them in every model lets
 * the writer name what it lost and the "Nothing is lost in writing" check
 * fail for it.
 */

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

/** "2 charts", "1 pivot table". */
function countText(plural: string, count: number): string {
  const kind = KINDS.find(([, other]) => other === plural);
  return `${count} ${count === 1 && kind ? kind[0] : plural}`;
}

/** What `before` holds that `after` has fewer of, as "2 charts", "1 pivot table"; empty when nothing. */
export function lostParts(before: Record<string, number>, after: Record<string, number>): string[] {
  return KINDS.flatMap(([, plural]) => {
    const missing = (before[plural] ?? 0) - (after[plural] ?? 0);
    return missing > 0 ? [countText(plural, missing)] : [];
  });
}

/** "a, b and c". */
export function listText(items: string[]): string {
  return items.length < 2
    ? (items[0] ?? '')
    : `${items.slice(0, -1).join(', ')} and ${items[items.length - 1]}`;
}
