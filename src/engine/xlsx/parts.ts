/**
 * What a workbook package holds beyond its cells, counted by kind: charts,
 * pivot tables, pictures, comments, macros... The cell model cannot show
 * these, so a writer that drops one (the rebuild writer drops what ExcelJS
 * does not model) would lose it silently. Counting them in every model lets
 * the writer name what it lost and the "Nothing is lost in writing" check
 * fail for it.
 */

import type { Package } from '../common/archive';
import { isInternalTarget } from '../common/relationships';
import type { Limits } from '../common/limits';
import { XmlText } from '../common/xml-edit';
import { reach } from './carry';
import { sheetTail, workbookParts } from './items-read';
import { contentTypeOf } from './macros';
import { folderOf, parseRelationships, relsPathFor, resolveTarget } from './package';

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
  ['data connection list', 'data connection lists', /^xl\/connections\.xml$/i],
  ['query table', 'query tables', /^xl\/queryTables\/[^/]+\.xml$/i],
  [
    'custom XML part (Power Query, add-in data)',
    'custom XML parts (Power Query, add-in data)',
    /^customXml\/item\d+\.xml$/i,
  ],
  [
    'cell metadata part (dynamic arrays, data types)',
    'cell metadata parts (dynamic arrays, data types)',
    /^xl\/metadata\.xml$/i,
  ],
  ['pivot cache', 'pivot caches', /^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/i],
  ['rich value part', 'rich value parts', /^xl\/richData\/[^/]+\.xml$/i],
];

/**
 * Parts every writer writes afresh or that go with another kind: these are
 * not counted by content type. Any other part a package holds is counted by
 * its content type, so a part of a kind nobody listed is still named when lost.
 */
const WRITTEN_AFRESH =
  /(\.main\+xml|worksheet\+xml|styles\+xml|theme\+xml|sharedStrings\+xml|calcChain\+xml|core-properties\+xml|extended-properties\+xml|relationships\+xml|customXmlProperties\+xml|pivotCacheRecords\+xml)$/;

/** Friendly names of content types counted that way. */
const TYPE_NAMES: Array<[singular: string, plural: string, test: RegExp]> = [
  ['printer settings part', 'printer settings parts', /printerSettings$/],
  ['chart sheet', 'chart sheets', /chartsheet\+xml$/],
  ['custom document property list', 'custom document property lists', /custom-properties\+xml$/],
  ['threaded comment person list', 'threaded comment person lists', /person\+xml$/],
];

/** Keys of counts by content type, and of links to outside the package by relationship type. */
const TYPE_KEY = '\u0001';
const LINK_KEY = '\u0002';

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
  ['sheet filter', 'sheet filters', ['autoFilter'], false],
  ['sort order', 'sort orders', ['sortState'], false],
  ['ignored error check', 'ignored error checks', ['ignoredError'], false],
  ['watched cell', 'watched cells', ['cellWatch'], false],
  ['what-if scenario', 'what-if scenarios', ['scenario'], false],
  ['data consolidation setting', 'data consolidation settings', ['dataConsolidate'], false],
  ['page break', 'page breaks', ['brk'], false],
];

/** What lives in a sheet's cells that the cell model does not hold, found by its markup. */
const CELL_KINDS: Array<[singular: string, plural: string, test: RegExp]> = [
  ['array formula', 'array formulas', /<(?:\w+:)?f\b[^>]*\bt="array"/g],
  ['what-if data table', 'what-if data tables', /<(?:\w+:)?f\b[^>]*\bt="dataTable"/g],
  ['dynamic array cell', 'dynamic array cells', /<(?:\w+:)?c\b[^>]*\bcm="/g],
  [
    'rich value cell (picture in a cell, linked data type)',
    'rich value cells (pictures in cells, linked data types)',
    /<(?:\w+:)?c\b[^>]*\bvm="/g,
  ],
];

const SHEET_NAMES = [
  'tail',
  '*:extLst',
  ...SHEET_KINDS.flatMap(([, , locals]) => locals.map((local) => `*:${local}`)),
];

/** Keys of in-sheet counts: the kind's plural, then the sheet. */
const SHEET_KEY = '\u0000';

/** Keys of a drawing's shapes: this, the sheet, then the shape (`shapeKey`). */
const SHAPE_KEY = '\u0003';
const FIELD = '\u0004';
const DRAWING_RELATIONSHIP = /\/drawing$/;
const ANCHORS = ['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor'];
/** A drawing's shapes by element, as a person calls them. */
const SHAPES: Record<string, string> = {
  sp: 'shape',
  pic: 'picture',
  grpSp: 'group of shapes',
  cxnSp: 'connector',
};
const DRAWING_NAMES = [
  '*:wsDr',
  ...ANCHORS.map((name) => `*:${name}`),
  ...Object.keys(SHAPES).map((name) => `*:${name}`),
  '*:cNvPr',
  '*:cNvSpPr',
  '*:t',
];

/** An element's name without its prefix. */
const localName = (name: string): string => name.replace(/^.*:/, '');

/**
 * The shapes of a sheet's drawings, each as its kind, name, alt text and
 * text: a writer that drops a text box or a picture's alt text loses a
 * shape the part counts do not see (eleventh review, must 3). Where a shape
 * sits is left out: rows inserted above move it, which loses nothing. A
 * chart's frame is left out too: the chart is counted as a part.
 */
function shapesOf(pkg: Package, sheetPath: string, limits: Limits): string[] {
  const rels = parseRelationships(pkg.text(relsPathFor(sheetPath)) ?? '', limits.depth);
  const out: string[] = [];
  for (const rel of rels) {
    if (!isInternalTarget(rel.mode) || !DRAWING_RELATIONSHIP.test(rel.type ?? '')) continue;
    const xml = pkg.text(resolveTarget(folderOf(sheetPath), rel.target));
    if (!xml) continue;
    const drawing = new XmlText(xml, DRAWING_NAMES, limits.depth);
    for (const anchor of drawing.elements.filter((element) =>
      ANCHORS.includes(localName(element.name)),
    )) {
      for (const shape of anchor.children.filter((child) => localName(child.name) in SHAPES)) {
        const inside: typeof drawing.elements = [];
        const walk = (element: (typeof inside)[number]) => {
          for (const child of element.children) {
            inside.push(child);
            walk(child);
          }
        };
        walk(shape);
        const props = inside.find((element) => localName(element.name) === 'cNvPr');
        const textBox = inside.some(
          (element) =>
            localName(element.name) === 'cNvSpPr' && drawing.attribute(element, 'txBox') === '1',
        );
        const text = inside
          .filter((element) => localName(element.name) === 't')
          .map((element) => drawing.textOf(element) ?? '')
          .join('');
        out.push(
          [
            textBox ? 'text box' : SHAPES[localName(shape.name)],
            (props && drawing.attribute(props, 'name')) ?? '',
            (props && drawing.attribute(props, 'descr')) ?? '',
            text,
          ].join(FIELD),
        );
      }
    }
  }
  return out;
}

/** A lost shape as a person reads it: "the text box “TextBox 1” on “Sheet1”, with its text". */
function shapeText(key: string, missing: number): string {
  const [sheet = '', shape = ''] = key.slice(SHAPE_KEY.length).split(SHEET_KEY);
  const [kind = 'shape', name = '', descr = '', text = ''] = shape.split(FIELD);
  const what = [text && 'its text', descr && 'its alt text'].filter(Boolean).join(' and ');
  const which = name ? `the ${kind} “${name}”` : `a ${kind}`;
  const times = missing > 1 ? ` (${missing} of them)` : '';
  return `${which} on “${sheet}”${what ? `, with ${what}` : ''}${times}`;
}

/**
 * How many of each kind a package holds: its parts (as `partInventory`) and,
 * sheet by sheet, what lives inside each sheet (`SHEET_KINDS`).
 */
export function inventory(
  pkg: Package,
  limits: Limits,
  /** sheets deleted on purpose: they and what only they reach are not counted */
  deleted: ReadonlySet<string> = new Set(),
): Record<string, number> {
  const parts = workbookParts(pkg, limits);
  const gone = new Set<string>();
  for (const sheet of deleted) {
    const path = parts?.sheets.get(sheet);
    if (path !== undefined) reach(pkg, path, gone);
  }
  const names = pkg.names.filter((name) => !gone.has(name));
  const counts = partInventory(names);
  const types = pkg.text('[Content_Types].xml') ?? '';
  for (const name of names) {
    if (name.endsWith('/') || KINDS.some(([, , test]) => test.test(name))) continue;
    if (name === '[Content_Types].xml') continue;
    const type = contentTypeOf(types, name) ?? 'unknown';
    if (WRITTEN_AFRESH.test(type)) continue;
    const key = `${TYPE_KEY}${type}`;
    counts[key] = (counts[key] ?? 0) + 1;
  }
  // links to outside the package, other than hyperlinks (counted in their sheets)
  for (const name of names) {
    if (!name.endsWith('.rels')) continue;
    for (const rel of parseRelationships(pkg.text(name) ?? '', limits.depth))
      if (!isInternalTarget(rel.mode) && !rel.type.endsWith('/hyperlink')) {
        const key = `${LINK_KEY}${rel.type.replace(/^.*\//, '')}`;
        counts[key] = (counts[key] ?? 0) + 1;
      }
  }
  for (const [sheet, path] of parts?.sheets ?? []) {
    if (deleted.has(sheet)) continue;
    const bytes = pkg.content(path);
    if (bytes)
      for (const [, plural, test] of CELL_KINDS) {
        const found = bytes.toString('latin1').match(test)?.length ?? 0;
        if (found) counts[`${plural}${SHEET_KEY}${sheet}`] = found;
      }
    for (const shape of shapesOf(pkg, path, limits)) {
      const key = `${SHAPE_KEY}${sheet}${SHEET_KEY}${shape}`;
      counts[key] = (counts[key] ?? 0) + 1;
    }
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
  const kind = [...KINDS, ...SHEET_KINDS, ...CELL_KINDS].find(([, other]) => other === plural);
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
  for (const [key, count] of Object.entries(before)) {
    const missing = count - (after[key] ?? 0);
    if (missing <= 0) continue;
    if (key.startsWith(TYPE_KEY)) {
      const type = key.slice(TYPE_KEY.length);
      const named = TYPE_NAMES.find(([, , test]) => test.test(type));
      lost.push(
        named
          ? `${missing} ${missing === 1 ? named[0] : named[1]}`
          : `${missing} ${missing === 1 ? 'part' : 'parts'} of type “${type}”`,
      );
    } else if (key.startsWith(SHAPE_KEY)) lost.push(shapeText(key, missing));
    else if (key.startsWith(LINK_KEY))
      lost.push(
        `${missing} ${missing === 1 ? 'link' : 'links'} to an outside file (${key.slice(LINK_KEY.length)})`,
      );
  }
  for (const [, plural] of [...SHEET_KINDS, ...CELL_KINDS])
    for (const [key, count] of Object.entries(before)) {
      const [kind, sheet] = key.split(SHEET_KEY);
      if (kind !== plural || sheet === undefined) continue;
      const missing = count - (after[key] ?? 0);
      if (missing > 0) lost.push(`${countText(plural, missing)} on “${sheet}”`);
    }
  return lost;
}

/**
 * The kinds two tallies hold different counts of (the package's own stamp
 * left out), as `inventory` keys: compared by key, an added part and the
 * same part removed the other way are one place (selfcheck.ts).
 */
export function partsDiffering(a: Record<string, number>, b: Record<string, number>): string[] {
  return [...new Set([...Object.keys(a), ...Object.keys(b)])].filter(
    (key) => !key.endsWith('custom-properties+xml') && (a[key] ?? 0) !== (b[key] ?? 0),
  );
}

/**
 * A kind of the tally as a bare place, no count and no article: "charts",
 * "hyperlinks on “Data”", "text box “TextBox 1” on “Sheet1”".
 */
export function partPlace(key: string): string {
  if (key.startsWith(SHAPE_KEY)) {
    const [sheet = '', shape = ''] = key.slice(SHAPE_KEY.length).split(SHEET_KEY);
    const [kind = 'shape', name = ''] = shape.split(FIELD);
    return name ? `${kind} “${name}” on “${sheet}”` : `${kind} without a name on “${sheet}”`;
  }
  if (key.startsWith(TYPE_KEY)) {
    const type = key.slice(TYPE_KEY.length);
    return TYPE_NAMES.find(([, , test]) => test.test(type))?.[1] ?? `parts of type “${type}”`;
  }
  if (key.startsWith(LINK_KEY)) return `links to an outside file (${key.slice(LINK_KEY.length)})`;
  const [plural, sheet] = key.split(SHEET_KEY);
  return sheet === undefined ? plural : `${plural} on “${sheet}”`;
}

/** "a, b and c". */
export function listText(items: string[]): string {
  return items.length < 2
    ? (items[0] ?? '')
    : `${items.slice(0, -1).join(', ')} and ${items[items.length - 1]}`;
}

/** What kind of part a part is, as a person would name one ("chart"); undefined for a kind not listed. */
export function partKindName(name: string): string | undefined {
  return KINDS.find(([, , test]) => test.test(name))?.[0];
}
