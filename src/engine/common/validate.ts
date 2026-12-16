/**
 * A package validator: what Excel or Word would call a damaged file, or
 * repair on opening, found in a package a writer produced. It reads the
 * written bytes (not a model) so it catches what the model cannot show:
 *
 * - every relationship target inside the package exists, and every `r:id`
 *   a part uses resolves in that part's relationships;
 * - the content types cover every part;
 * - a workbook's tables hold their header, at least one data row and their
 *   totals row, their filter is the table without the totals row, their
 *   column count is their width and their sort is inside them;
 * - no empty sqref and no one-cell merge;
 * - an array formula's range holds its cell, a shared formula's group has
 *   its first cell, and the cm and vm indexes of cells exist in the metadata;
 * - no #REF! in a rule formula or a defined name (`kind: 'ref'`, which a
 *   caller may expect when the cells named were deleted, and the write said so);
 * - every cell's formula whole (formula-shape.ts: brackets and quotes closed,
 *   operators with what they apply to), the check a typed formula passes too.
 *
 * The tests run it on every file the writers produce; the writers run the
 * package checks (`cells: false`) on what they write.
 */
import { attributesOf } from './xml';
import { isInternalTarget } from './relationships';
import { contentTypeOf } from './content-types';
import { Package, readPackage } from './archive';
import { DEFAULT_LIMITS } from './limits';
import { EXCEL_ERRORS } from './excel-errors';
import { formulaProblem } from './formula-shape';
import { isRelationshipsNamespace, isRelationshipType, relationshipPrefixes } from './namespaces';
import { storedPrefix } from '../xlsx/excel-functions';
import { misstoredFunctions } from '../xlsx/stored-form';

export interface PackageProblem {
  /** 'ref' for a #REF! left in a formula; 'package' for everything else */
  kind: 'package' | 'ref';
  /** a defined name's name, for a #REF! in one */
  name?: string;
  /** a #REF! in a cell's formula, not a rule's */
  cell?: boolean;
  /** a #REF! in a chart's series, a sparkline's source or a pivot table's source */
  item?: 'chart' | 'sparkline' | 'pivot';
  where: string;
  message: string;
}

function text(pkg: Package, name: string): string {
  const bytes = pkg.content(name);
  if (!bytes) return '';
  const bom = bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf ? 3 : 0;
  return bytes.toString('utf8', bom);
}

function resolve(folder: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const out: string[] = [];
  for (const part of `${folder}/${target}`.split('/')) {
    if (part === '..') out.pop();
    else if (part && part !== '.') out.push(part);
  }
  return out.join('/');
}

const folderOf = (part: string): string => part.slice(0, Math.max(0, part.lastIndexOf('/')));

/** The part a relationships part belongs to: '' for the package's own. */
function sourceOf(rels: string): string {
  const match = /^(.*?)_rels\/([^/]*)\.rels$/.exec(rels);
  return match ? `${match[1]}${match[2]}` : '';
}

const relsOf = (part: string): string =>
  `${folderOf(part) ? `${folderOf(part)}/` : ''}_rels/${part.slice(part.lastIndexOf('/') + 1)}.rels`;

interface Rel {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

function relationships(pkg: Package, part: string): Rel[] {
  return (text(pkg, relsOf(part)).match(/<Relationship\b[^>]*>/g) ?? []).map((tag) => {
    const a = attributesOf(tag);
    return {
      id: a.Id ?? '',
      type: a.Type ?? '',
      target: a.Target ?? '',
      external: !isInternalTarget(a.TargetMode),
    };
  });
}

/** Relationships, `r:id`s and content types: what every package must get right. */
function packageProblems(pkg: Package): PackageProblem[] {
  const problems: PackageProblem[] = [];
  const problem = (where: string, message: string): void => {
    problems.push({ kind: 'package', where, message });
  };
  const names = pkg.names.filter((name) => !name.endsWith('/'));
  const types = text(pkg, '[Content_Types].xml');
  if (!types) problem('[Content_Types].xml', 'the package has no content types');
  for (const name of names)
    if (name !== '[Content_Types].xml' && !contentTypeOf(types, name))
      problem(name, 'no content type covers this part');
  for (const tag of types.match(/<Override\b[^>]*>/g) ?? []) {
    const part = (attributesOf(tag).PartName ?? '').replace(/^\//, '');
    if (!pkg.has(part))
      problem(`/${part}`, 'a content type is declared for a part that is not there');
  }
  for (const rels of names.filter((name) => name.endsWith('.rels'))) {
    const source = sourceOf(rels);
    if (source && !pkg.has(source))
      problem(rels, `relationships of “${source}”, which is not there`);
    const ids = new Set<string>();
    for (const tag of text(pkg, rels).match(/<Relationship\b[^>]*>/g) ?? []) {
      const a = attributesOf(tag);
      if (ids.has(a.Id ?? '')) problem(rels, `the relationship id “${a.Id}” is used twice`);
      ids.add(a.Id ?? '');
      if (!isInternalTarget(a.TargetMode)) continue;
      const target = resolve(folderOf(source), (a.Target ?? '').replace(/#.*$/, ''));
      if (!pkg.has(target)) problem(rels, `“${a.Id}” points at “${target}”, which is not there`);
    }
  }
  for (const name of names) {
    if (!/\.(xml|vml)$/i.test(name)) continue;
    const xml = text(pkg, name);
    const prefixes = [...xml.matchAll(/xmlns:([\w.-]+)="([^"]*)"/g)]
      .filter((match) => isRelationshipsNamespace(match[2]))
      .map((match) => match[1]);
    if (!prefixes.length) continue;
    const ids = new Set(relationships(pkg, name).map((rel) => rel.id));
    const used = new RegExp(`\\s(?:${prefixes.join('|')}):[\\w]+="([^"]*)"`, 'g');
    for (const match of xml.matchAll(used))
      if (!ids.has(match[1]))
        problem(name, `the relationship “${match[1]}” it uses is not in its relationships`);
  }
  return problems;
}

interface Range {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

function cellOf(address: string): { r: number; c: number } | null {
  const match = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(address.trim());
  if (!match) return null;
  let c = 0;
  for (const letter of match[1].toUpperCase()) c = c * 26 + letter.charCodeAt(0) - 64;
  return { r: Number(match[2]), c };
}

function rangeOf(ref: string): Range | null {
  const [from, to] = ref.split(':');
  const a = cellOf(from);
  const b = to === undefined ? a : cellOf(to);
  if (!a || !b) return null;
  return {
    r1: Math.min(a.r, b.r),
    c1: Math.min(a.c, b.c),
    r2: Math.max(a.r, b.r),
    c2: Math.max(a.c, b.c),
  };
}

const inside = (inner: Range, outer: Range): boolean =>
  inner.r1 >= outer.r1 && inner.r2 <= outer.r2 && inner.c1 >= outer.c1 && inner.c2 <= outer.c2;

const sameRange = (a: Range, b: Range): boolean =>
  a.r1 === b.r1 && a.r2 === b.r2 && a.c1 === b.c1 && a.c2 === b.c2;

/** A table part's shape: header, data, totals, filter, columns and sort. */
function tableProblems(xml: string, where: string): string[] {
  const problems: string[] = [];
  const table = attributesOf(/<(?:\w+:)?table\b[^>]*>/.exec(xml)?.[0] ?? '');
  const ref = rangeOf(table.ref ?? '');
  if (!ref) return [`the table has no range (“${table.ref ?? ''}”)`];
  const header = Number(table.headerRowCount ?? 1);
  const totals = Number(table.totalsRowCount ?? 0);
  const height = ref.r2 - ref.r1 + 1;
  if (height - header - totals < 1)
    problems.push(
      `the table ${table.ref} has no data row (${header} header and ${totals} totals rows)`,
    );
  const filter = /<(?:\w+:)?autoFilter\b[^>]*>/.exec(xml);
  if (filter) {
    const filterRef = rangeOf(attributesOf(filter[0]).ref ?? '');
    const expected = { ...ref, r2: ref.r2 - totals };
    if (!filterRef || !sameRange(filterRef, expected))
      problems.push(
        `the table ${table.ref}'s filter is ${attributesOf(filter[0]).ref ?? 'empty'}, not the table without its totals row`,
      );
  }
  const columns = attributesOf(/<(?:\w+:)?tableColumns\b[^>]*>/.exec(xml)?.[0] ?? '');
  const columnCount = (xml.match(/<(?:\w+:)?tableColumn\b/g) ?? []).length;
  const width = ref.c2 - ref.c1 + 1;
  if (columnCount !== width || (columns.count !== undefined && Number(columns.count) !== width))
    problems.push(
      `the table ${table.ref} is ${width} columns wide but lists ${columnCount} (count ${columns.count ?? 'none'})`,
    );
  for (const sort of xml.match(/<(?:\w+:)?sortState\b[^>]*>/g) ?? []) {
    const sortRef = rangeOf(attributesOf(sort).ref ?? '');
    if (!sortRef || !inside(sortRef, ref))
      problems.push(
        `the table ${table.ref} sorts ${attributesOf(sort).ref ?? 'nothing'}, outside it`,
      );
  }
  return problems.map((message) => `${where}: ${message}`);
}

/** The formula types of the file format (ST_CellFormulaType); any other is a file Excel repairs. */
const FORMULA_TYPES = new Set(['normal', 'array', 'dataTable', 'shared']);

const CELL = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g;
const FORMULA = /<(?:\w+:)?f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?f>)/;

/** The cells of a sheet: array ranges, shared groups, cm and vm. */
function cellProblems(xml: string, sheet: string, metadata: { cm: number; vm: number }): string[] {
  const problems: string[] = [];
  const masters = new Map<string, Range | null>();
  const members = new Map<string, Array<{ r: number; c: number }>>();
  for (const match of xml.matchAll(CELL)) {
    const a = attributesOf(`<c${match[1]}>`);
    const at = cellOf(a.r ?? '');
    const address = `${sheet}!${a.r ?? '?'}`;
    if (a.cm !== undefined && !(Number(a.cm) >= 1 && Number(a.cm) <= metadata.cm))
      problems.push(
        `${address}: cm="${a.cm}" is not in the metadata (${metadata.cm} cell metadata records)`,
      );
    if (a.vm !== undefined && !(Number(a.vm) >= 1 && Number(a.vm) <= metadata.vm))
      problems.push(
        `${address}: vm="${a.vm}" is not in the metadata (${metadata.vm} value metadata records)`,
      );
    const formula = match[2] && FORMULA.exec(match[2]);
    if (!formula || !at) continue;
    const f = attributesOf(`<f${formula[1]}>`);
    if (f.t !== undefined && !FORMULA_TYPES.has(f.t))
      problems.push(`${address}: its formula is of the type “${f.t}”, which Excel does not know`);
    if (f.t === 'array' || f.t === 'dataTable') {
      const ref = rangeOf(f.ref ?? '');
      if (
        !ref ||
        !withinSheet(ref) ||
        !inside({ r1: at.r, c1: at.c, r2: at.r, c2: at.c }, ref) ||
        ref.r1 !== at.r ||
        ref.c1 !== at.c
      )
        problems.push(
          `${address}: its ${f.t} formula's range “${f.ref ?? ''}” does not start at it`,
        );
    } else if (f.t === 'shared' && f.si !== undefined) {
      if (f.ref !== undefined) masters.set(f.si, rangeOf(f.ref));
      // appended in place: a group may hold every cell of a column
      const group = members.get(f.si);
      if (group) group.push(at);
      else members.set(f.si, [at]);
    }
  }
  for (const [si, cells] of members) {
    const master = masters.get(si);
    if (master === undefined)
      problems.push(
        `${sheet}: the shared formula group ${si} has no first cell holding its formula`,
      );
    else if (
      !master ||
      cells.some((cell) => !inside({ r1: cell.r, c1: cell.c, r2: cell.r, c2: cell.c }, master))
    )
      problems.push(`${sheet}: the shared formula group ${si} has cells outside its range`);
  }
  return problems;
}

/** A sheet's merges, sqrefs and rule formulas. */
function sheetProblems(xml: string, sheet: string): PackageProblem[] {
  const problems: PackageProblem[] = [];
  for (const tag of xml.match(/<(?:\w+:)?mergeCell\b[^>]*>/g) ?? []) {
    const ref = rangeOf(attributesOf(tag).ref ?? '');
    if (!ref || (ref.r1 === ref.r2 && ref.c1 === ref.c2))
      problems.push({
        kind: 'package',
        where: sheet,
        message: `a one-cell or empty merge (“${attributesOf(tag).ref ?? ''}”)`,
      });
  }
  for (const match of xml.matchAll(/\bsqref="\s*"|<(?:\w+:)?sqref>\s*<\/(?:\w+:)?sqref>/g))
    problems.push({ kind: 'package', where: sheet, message: `an empty sqref (${match[0]})` });
  const tail = xml.slice(Math.max(0, xml.lastIndexOf('</sheetData>')));
  // a sparkline's source is an xm:f inside the sheet's sparkline groups
  const sparklines = [
    ...tail.matchAll(/<(?:\w+:)?sparklineGroups\b[\s\S]*?<\/(?:\w+:)?sparklineGroups>/g),
  ].map((group) => [group.index, group.index + group[0].length]);
  for (const match of tail.matchAll(
    /<((?:\w+:)?(?:formula|formula1|formula2|f))>([^<]*#REF![^<]*)</g,
  ))
    problems.push(
      sparklines.some(([from, to]) => match.index >= from && match.index < to)
        ? {
            kind: 'ref',
            where: sheet,
            item: 'sparkline',
            message: `#REF! in a sparkline's source: ${match[2]}`,
          }
        : { kind: 'ref', where: sheet, message: `#REF! in a rule formula: ${match[2]}` },
    );
  return problems;
}

const MAX_ROW = 1_048_576;
const MAX_COL = 16_384;
const withinSheet = (range: Range): boolean =>
  range.r1 >= 1 && range.c1 >= 1 && range.r2 <= MAX_ROW && range.c2 <= MAX_COL;
const overlap = (a: Range, b: Range): boolean =>
  a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;

/** A worksheet's top-level elements in the order the schema requires (Excel repairs another). */
const SHEET_ORDER = [
  'sheetPr',
  'dimension',
  'sheetViews',
  'sheetFormatPr',
  'cols',
  'sheetData',
  'sheetCalcPr',
  'sheetProtection',
  'protectedRanges',
  'scenarios',
  'autoFilter',
  'sortState',
  'dataConsolidate',
  'customSheetViews',
  'mergeCells',
  'phoneticPr',
  'conditionalFormatting',
  'dataValidations',
  'hyperlinks',
  'printOptions',
  'pageMargins',
  'pageSetup',
  'headerFooter',
  'rowBreaks',
  'colBreaks',
  'customProperties',
  'cellWatches',
  'ignoredErrors',
  'smartTags',
  'drawing',
  'legacyDrawing',
  'legacyDrawingHF',
  'drawingHF',
  'picture',
  'oleObjects',
  'controls',
  'webPublishItems',
  'tableParts',
  'extLst',
];

/** The local names of an element's children, in order, found by depth (no parser: the part is verified). */
function topLevel(xml: string): string[] {
  const out: string[] = [];
  let depth = 0;
  for (const match of xml.matchAll(/<(\/)?([\w.-]+:)?([\w.-]+)\b[^>]*?(\/)?>/g)) {
    if (match[0].startsWith('<?') || match[0].startsWith('<!')) continue;
    if (match[1]) depth--;
    else {
      if (depth === 1) out.push(match[3]);
      if (!match[4]) depth++;
    }
  }
  return out;
}

/** Where `names` leave the schema's order: the first element that comes too late. */
function outOfOrder(names: string[]): string | undefined {
  let last = -1;
  for (const name of names) {
    const at = SHEET_ORDER.indexOf(name);
    if (at < 0) continue;
    if (at < last) return name;
    last = at;
  }
  return undefined;
}

/** What a workbook's cells may point at: shared strings, cell formats, rule formats, tables. */
interface BookFacts {
  strings: number;
  xfs: number;
  dxfs: number;
  /** each table's lower-cased name and its columns' lower-cased names */
  tables: Map<string, Set<string>>;
  /** the functions found stored without their prefix, said once each */
  misstored: Set<string>;
}

/** The last column a sheet has (XFD). */
const MAX_COLUMN = 16384;

/** The number formats Excel has without a definition in the file (0 to 163 are its own). */
const FIRST_CUSTOM_FORMAT = 164;

/**
 * The styles part's formats each pointing at what the part has: a font, fill
 * and border by number, a named style (cell formats only), and a number
 * format Excel has or the part defines. Excel repairs a file where one points
 * at nothing.
 */
function styleProblems(xml: string): string[] {
  if (!xml) return [];
  const counts = {
    fontId: listed(xml, 'fonts', 'font'),
    fillId: listed(xml, 'fills', 'fill'),
    borderId: listed(xml, 'borders', 'border'),
    xfId: listed(xml, 'cellStyleXfs', 'xf'),
  };
  // defined by <numFmts> alone: a rule's differential format (<dxf>) has a <numFmt> of its own
  const numFmts = /<(?:\w+:)?numFmts\b[^>]*>([\s\S]*?)<\/(?:\w+:)?numFmts>/.exec(xml)?.[1] ?? '';
  const defined = new Set(
    (numFmts.match(/<(?:\w+:)?numFmt\b[^>]*>/g) ?? []).map((tag) => attributesOf(tag).numFmtId),
  );
  const problems: string[] = [];
  for (const [list, named] of [
    ['cellStyleXfs', false],
    ['cellXfs', true],
  ] as const) {
    const body =
      new RegExp(`<(?:\\w+:)?${list}\\b[^>]*?(?:/>|>([\\s\\S]*?)</(?:\\w+:)?${list}>)`).exec(
        xml,
      )?.[1] ?? '';
    (body.match(/<(?:\w+:)?xf\b[^>]*>/g) ?? []).forEach((tag, index) => {
      const a = attributesOf(tag);
      const keys: Array<keyof typeof counts> = [
        'fontId',
        'fillId',
        'borderId',
        ...(named ? (['xfId'] as const) : []),
      ];
      for (const key of keys) {
        const value = a[key];
        if (value !== undefined && !(Number(value) >= 0 && Number(value) < counts[key]))
          problems.push(
            `the format ${index} of ${list} has ${key}="${value}", which the styles do not have (${counts[key]})`,
          );
      }
      const format = a.numFmtId;
      if (format !== undefined && Number(format) >= FIRST_CUSTOM_FORMAT && !defined.has(format))
        problems.push(
          `the format ${index} of ${list} has the number format ${format}, which the styles do not define`,
        );
    });
  }
  return problems;
}

/** Sheet-level checks that read the whole part: order, merges, columns, links, rule formats. */
function sheetShapeProblems(xml: string, sheet: string, facts: BookFacts): string[] {
  const problems: string[] = [];
  const late = outOfOrder(topLevel(xml));
  if (late) problems.push(`<${late}> is out of the order the schema requires`);
  const merges: Range[] = [];
  for (const tag of xml.match(/<(?:\w+:)?mergeCell\b[^>]*>/g) ?? []) {
    const ref = rangeOf(attributesOf(tag).ref ?? '');
    if (!ref) continue;
    if (!withinSheet(ref)) problems.push(`the merge ${attributesOf(tag).ref} is off the sheet`);
    const other = merges.find((merge) => overlap(merge, ref));
    if (other) problems.push(`the merge ${attributesOf(tag).ref} overlaps another`);
    merges.push(ref);
  }
  // column definitions: each a run of columns on the sheet, no two over the same column
  const runs: Array<[number, number]> = [];
  const cols = /<cols\b[^>]*>([\s\S]*?)<\/cols>/.exec(xml)?.[1] ?? '';
  for (const tag of cols.match(/<col\b[^>]*>/g) ?? []) {
    const { min, max } = attributesOf(tag);
    const [from, to] = [Number(min), Number(max)];
    if (
      !Number.isInteger(from) ||
      !Number.isInteger(to) ||
      from < 1 ||
      to < from ||
      to > MAX_COLUMN
    ) {
      problems.push(`the column definition ${min}:${max} is not a run of columns`);
      continue;
    }
    if (runs.some(([a, b]) => from <= b && a <= to))
      problems.push(`the column definitions overlap at columns ${from} to ${to}`);
    runs.push([from, to]);
  }
  for (const tag of xml.match(/<(?:\w+:)?hyperlink\b[^>]*>/g) ?? []) {
    const ref = attributesOf(tag).ref ?? '';
    const range = rangeOf(ref);
    if (!range || !withinSheet(range)) problems.push(`a link's cell “${ref}” is not a cell`);
  }
  for (const tag of xml.match(/<(?:\w+:)?cfRule\b[^>]*>/g) ?? []) {
    const dxf = attributesOf(tag).dxfId;
    if (dxf !== undefined && !(Number(dxf) >= 0 && Number(dxf) < facts.dxfs))
      problems.push(`a rule's format dxfId="${dxf}" is not in the styles (${facts.dxfs})`);
  }
  return problems.map((message) => `${sheet}: ${message}`);
}

/**
 * A table's column named in a structured reference, after any special items
 * (#Headers, #Data, #Totals, #All, #This Row), each read whole: Table1[#Headers]
 * names no column (it was read as one named “s”).
 */
const STRUCTURED =
  /(?<![\w.])([A-Za-z_\\][\w.]*)\[(?:\[?#[\w ]+(?=\])\]?,?\s*)*\[?([^\][#][^\]]*)\]?\]/g;

/** The functions stored without their prefix, by formula text: a shared formula's cells repeat it. */
const misstoredByText = new Map<string, string[]>();

/** The functions a formula calls without the prefix Excel stores them with (stored-form.ts). */
function misstored(formula: string): string[] {
  let names = misstoredByText.get(formula);
  if (names === undefined) {
    if (misstoredByText.size > 10_000) misstoredByText.clear();
    names = misstoredFunctions(formula);
    misstoredByText.set(formula, names);
  }
  return names;
}

/** Every cell: its address, its row, the order, the indexes it uses, its value's type, its formula. */
function cellValueProblems(xml: string, sheet: string, facts: BookFacts): PackageProblem[] {
  const problems: PackageProblem[] = [];
  const problem = (message: string): void => {
    problems.push({ kind: 'package', where: sheet, message: `${sheet}!${message}` });
  };
  let lastRow = 0;
  for (const row of xml.matchAll(/<(?:\w+:)?row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?row>)/g)) {
    const r = Number(attributesOf(`<row${row[1]}>`).r);
    if (!Number.isInteger(r) || r < 1 || r > MAX_ROW) {
      problem(`row ${attributesOf(`<row${row[1]}>`).r ?? '?'}: not a row number`);
      continue;
    }
    if (r <= lastRow) problem(`row ${r}: ${r === lastRow ? 'twice' : 'out of order'}`);
    lastRow = Math.max(lastRow, r);
    let lastCol = 0;
    for (const cell of (row[2] ?? '').matchAll(CELL)) {
      const a = attributesOf(`<c${cell[1]}>`);
      const at = a.r === undefined ? null : cellOf(a.r);
      if (a.r !== undefined && (!at || at.c > MAX_COL)) {
        problem(`${a.r}: not a cell address`);
        continue;
      }
      if (at && at.r !== r) problem(`${a.r}: in row ${r}`);
      if (at && at.c <= lastCol) problem(`${a.r}: out of order in its row`);
      if (at) lastCol = at.c;
      const where = a.r ?? `row ${r}`;
      if (a.s !== undefined && !(Number(a.s) >= 0 && Number(a.s) < Math.max(1, facts.xfs)))
        problem(`${where}: style s="${a.s}" is not in the styles (${facts.xfs} cell formats)`);
      const value = /<(?:\w+:)?v>([^<]*)<\/(?:\w+:)?v>/.exec(cell[2] ?? '')?.[1];
      const type = a.t ?? 'n';
      if (value !== undefined) {
        if (type === 's' && !(Number(value) >= 0 && Number(value) < facts.strings))
          problem(`${where}: shared string ${value} is not in the table (${facts.strings})`);
        if (type === 'n' && value.trim() !== '' && !Number.isFinite(Number(value)))
          problem(`${where}: a number cell holds “${value}”`);
        if (type === 'b' && value !== '0' && value !== '1')
          problem(`${where}: a true/false cell holds “${value}”`);
        if (type === 'e' && !EXCEL_ERRORS.has(value))
          problem(`${where}: an error cell holds “${value}”, not an error Excel has`);
      }
      const formula = cell[2] && FORMULA.exec(cell[2]);
      const formulaText = formula?.[2] && unescape(formula[2]);
      if (!formulaText) continue;
      if (formulaText.includes('#REF!'))
        problems.push({
          kind: 'ref',
          cell: true,
          where: sheet,
          message: `${sheet}!${where}: #REF! in its formula`,
        });
      const malformed = formulaProblem(formulaText);
      if (malformed) problem(`${where}: its formula “${formulaText}” is not whole: ${malformed}`);
      // every function as Excel stores it: one newer than Excel 2007 without its prefix is #NAME?;
      // said once for each function, so a file that already held one excuses its copy moved
      for (const name of misstored(formulaText)) {
        const message = `a formula calls ${name} without the prefix Excel stores it with (${storedPrefix(name)}${name}), so Excel reads it as #NAME?`;
        if (!facts.misstored.has(name)) {
          facts.misstored.add(name);
          problems.push({ kind: 'package', where: `the formulas calling ${name}`, message });
        }
      }
      const bare = formulaText.replace(/"[^"]*"/g, '');
      for (const match of bare.matchAll(STRUCTURED)) {
        const columns = facts.tables.get(match[1].toLowerCase());
        // a table of this workbook (one of another is after its link, `[1]!Table1[Amt]`): Excel
        // drops a formula that names one there is not
        if (!columns && bare[(match.index ?? 0) - 1] !== '!')
          problem(`${where}: ${match[0]} names no table of the workbook`);
        // Excel escapes ' [ ] and # in a column name with an apostrophe
        const column = match[2].trim().replace(/'(.)/g, '$1').toLowerCase();
        if (columns && !columns.has(column))
          problem(`${where}: ${match[0]} names no column of ${match[1]}`);
      }
    }
  }
  return problems;
}

/** The text of a sheet's cell, for a table's header: inline or shared, with the shared strings. */
function headerTexts(xml: string, row: number, strings: string[]): Map<number, string> {
  const out = new Map<number, string>();
  const rowMatch = new RegExp(
    `<(?:\\w+:)?row\\b[^>]*\\br="${row}"[^>]*>([\\s\\S]*?)</(?:\\w+:)?row>`,
  ).exec(xml);
  for (const cell of (rowMatch?.[1] ?? '').matchAll(CELL)) {
    const a = attributesOf(`<c${cell[1]}>`);
    const at = cellOf(a.r ?? '');
    if (!at) continue;
    const body = cell[2] ?? '';
    const value = /<(?:\w+:)?v>([^<]*)<\/(?:\w+:)?v>/.exec(body)?.[1];
    const inline = [...body.matchAll(/<(?:\w+:)?t\b[^>]*>([^<]*)<\/(?:\w+:)?t>/g)]
      .map((m) => m[1])
      .join('');
    const textOf =
      a.t === 's' && value !== undefined
        ? strings[Number(value)]
        : a.t === 'inlineStr'
          ? inline
          : value;
    if (textOf !== undefined) out.set(at.c, unescape(textOf));
  }
  return out;
}

/** A column's letters, from its number (1 is A). */
function columnLetters(column: number): string {
  let out = '';
  for (let n = column; n > 0; n = Math.floor((n - 1) / 26))
    out = String.fromCodePoint(65 + ((n - 1) % 26)) + out;
  return out;
}

const unescape = (value: string): string =>
  value
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');

/** A Word document's references: notes and comments it names exist, sections' headers are headers. */
function wordProblems(pkg: Package, documentPart: string): PackageProblem[] {
  const problems: PackageProblem[] = [];
  const xml = text(pkg, documentPart);
  const rels = relationships(pkg, documentPart);
  const partOf = (type: string): string | undefined => {
    const rel = rels.find(
      (candidate) => candidate.type.endsWith(`/${type}`) && !candidate.external,
    );
    return rel ? resolve(folderOf(documentPart), rel.target) : undefined;
  };
  const idsIn = (part: string | undefined, element: string): Set<string> =>
    new Set(
      [
        ...(part ? text(pkg, part) : '').matchAll(
          new RegExp(`<w:${element}\\b[^>]*\\bw:id="([^"]*)"`, 'g'),
        ),
      ].map((match) => match[1]),
    );
  const checks: Array<[reference: string, part: string, element: string, what: string]> = [
    ['footnoteReference', 'footnotes', 'footnote', 'footnote'],
    ['endnoteReference', 'endnotes', 'endnote', 'endnote'],
    ['commentReference', 'comments', 'comment', 'comment'],
    ['commentRangeStart', 'comments', 'comment', 'comment'],
  ];
  for (const [reference, type, element, what] of checks) {
    const used = [...xml.matchAll(new RegExp(`<w:${reference}\\b[^>]*\\bw:id="([^"]*)"`, 'g'))];
    if (!used.length) continue;
    const ids = idsIn(partOf(type), element);
    for (const match of used)
      if (!ids.has(match[1]))
        problems.push({
          kind: 'package',
          where: documentPart,
          message: `the ${what} ${match[1]} it refers to is not in the document`,
        });
  }
  // two notes or comments of one number: a reference could mean either
  for (const [type, element, what] of [
    ['footnotes', 'footnote', 'footnotes'],
    ['endnotes', 'endnote', 'endnotes'],
    ['comments', 'comment', 'comments'],
  ] as const) {
    const part = partOf(type);
    if (!part) continue;
    const seen = new Set<string>();
    for (const match of text(pkg, part).matchAll(
      new RegExp(`<w:${element}\\b[^>]*\\bw:id="([^"]*)"`, 'g'),
    )) {
      if (seen.has(match[1]))
        problems.push({
          kind: 'package',
          where: part,
          message: `two ${what} are numbered ${match[1]}`,
        });
      seen.add(match[1]);
    }
  }
  // a section names one header and one footer of each type (default, first page, even pages)
  for (const section of xml.matchAll(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)) {
    const seen = new Set<string>();
    for (const match of section[0].matchAll(/<w:(header|footer)Reference\b([^>]*)/g)) {
      const type = /\bw:type="([^"]*)"/.exec(match[2])?.[1] ?? 'default';
      const key = `${type} ${match[1]}s`;
      if (seen.has(key))
        problems.push({
          kind: 'package',
          where: documentPart,
          message: `a section has two ${key}`,
        });
      seen.add(key);
    }
  }
  // a style or list the body uses is defined (review 8, item 6): Word shows such a paragraph
  // plain, and a merge that dropped the definition changed how it looks
  const stylesPart = partOf('styles');
  if (stylesPart) {
    const defined = new Set(
      [...text(pkg, stylesPart).matchAll(/<w:style\b[^>]*\bw:styleId="([^"]*)"/g)].map(
        (match) => match[1],
      ),
    );
    const used = new Set(
      [...xml.matchAll(/<w:(?:pStyle|rStyle|tblStyle)\b[^>]*\bw:val="([^"]*)"/g)].map(
        (match) => match[1],
      ),
    );
    for (const id of used)
      if (!defined.has(id))
        problems.push({
          kind: 'package',
          where: documentPart,
          message: `the style “${id}” it uses is not defined`,
        });
  }
  const numberingPart = partOf('numbering');
  const lists = numberingPart ? text(pkg, numberingPart) : '';
  const listsDefined = new Set(
    [...lists.matchAll(/<w:num\b[^>]*\bw:numId="(\d+)"/g)].map((match) => match[1]),
  );
  const formatsDefined = new Set(
    [...lists.matchAll(/<w:abstractNum\b[^>]*\bw:abstractNumId="(\d+)"/g)].map((match) => match[1]),
  );
  for (const id of new Set(
    [...xml.matchAll(/<w:numId\b[^>]*\bw:val="(\d+)"/g)].map((match) => match[1]),
  ))
    if (id !== '0' && !listsDefined.has(id))
      problems.push({
        kind: 'package',
        where: documentPart,
        message: `the list numbered ${id} it uses is not defined`,
      });
  for (const match of lists.matchAll(/<w:num\b[^>]*\bw:numId="(\d+)"[^>]*>([\s\S]*?)<\/w:num>/g)) {
    const format = /<w:abstractNumId\b[^>]*\bw:val="(\d+)"/.exec(match[2])?.[1];
    if (format !== undefined && !formatsDefined.has(format))
      problems.push({
        kind: 'package',
        where: numberingPart ?? documentPart,
        message: `the list numbered ${match[1]} uses the list format ${format}, which is not defined`,
      });
  }
  // the relationship id under whatever prefix the document binds to either form's namespace
  const ids = [...relationshipPrefixes(/<[^?!][^>]*>/.exec(xml)?.[0] ?? '')].join('|') || 'r';
  for (const match of xml.matchAll(
    new RegExp(`<w:(header|footer)Reference\\b[^>]*\\b(?:${ids}):id="([^"]*)"`, 'g'),
  )) {
    const rel = rels.find((candidate) => candidate.id === match[2]);
    if (rel && !rel.type.endsWith(`/${match[1]}`))
      problems.push({
        kind: 'package',
        where: documentPart,
        message: `a section's ${match[1]} “${match[2]}” points at a ${rel.type.slice(rel.type.lastIndexOf('/') + 1)}`,
      });
  }
  return problems;
}

/** What `validatePackage` checks beyond the package: cells too (slower on big sheets). */
export interface ValidateOptions {
  cells?: boolean;
}

/** How many `item` elements a part's `list` holds (none when there is no list). */
function listed(xml: string, list: string, item: string): number {
  const body =
    new RegExp(`<(?:\\w+:)?${list}\\b[^>]*?(?:/>|>([\\s\\S]*?)</(?:\\w+:)?${list}>)`).exec(
      xml,
    )?.[1] ?? '';
  return (body.match(new RegExp(`<(?:\\w+:)?${item}\\b`, 'g')) ?? []).length;
}

/** The sheets a formula names (not those of another workbook, not inside text). */
function sheetsNamed(formula: string): string[] {
  const out: string[] = [];
  const code = formula.replace(/"[^"]*"/g, '');
  for (const match of code.matchAll(
    /(?<![\]\w.'#])(?:'((?:[^']|'')+)'|([A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*))!/g,
  ))
    out.push((match[1]?.replace(/''/g, "'") ?? match[2]).toLowerCase());
  return out;
}

interface TableFacts {
  part: string;
  sheet: string;
  name: string;
  ref: Range | null;
  header: number;
  columns: string[];
}

/** Every problem in a written package; empty when there is none. */
export function validatePackage(
  source: Uint8Array | Package,
  options: ValidateOptions = {},
): PackageProblem[] {
  const pkg = source instanceof Package ? source : readPackage(source, DEFAULT_LIMITS);
  const problems = packageProblems(pkg);
  const office = relationships(pkg, '').find((rel) =>
    isRelationshipType(rel.type, 'officeDocument'),
  );
  const main = office && pkg.nameOf(resolve('', office.target));
  if (main && /^word\/[^/]+\.xml$/.test(main)) return [...problems, ...wordProblems(pkg, main)];
  const workbook = main;
  if (!workbook || !/\/workbook\.xml$|^xl\//.test(workbook)) return problems;
  const packageProblem = (where: string, message: string): void => {
    problems.push({ kind: 'package', where, message });
  };
  const book = text(pkg, workbook);
  const types = text(pkg, '[Content_Types].xml');
  const rels = relationships(pkg, workbook);
  const partFor = (type: string): string | undefined => {
    const rel = rels.find(
      (candidate) => candidate.type.endsWith(`/${type}`) && !candidate.external,
    );
    return rel && resolve(folderOf(workbook), rel.target);
  };
  const stylesXml = text(pkg, partFor('styles') ?? '');
  const stringsXml = text(pkg, partFor('sharedStrings') ?? '');
  const facts: BookFacts = {
    strings: (stringsXml.match(/<(?:\w+:)?si\b/g) ?? []).length,
    xfs: listed(stylesXml, 'cellXfs', 'xf'),
    dxfs: listed(stylesXml, 'dxfs', 'dxf'),
    tables: new Map(),
    misstored: new Set(),
  };
  for (const message of styleProblems(stylesXml)) packageProblem('Styles', message);
  // the sheet list: names and ids once each, each pointing at a sheet part of the right type
  const sheetTags = (book.match(/<(?:\w+:)?sheet\b[^>]*>/g) ?? []).map((tag) => attributesOf(tag));
  const names = new Set<string>();
  const ids = new Set<string>();
  const used = new Set<string>();
  const sheets: Array<{ name: string; part: string }> = [];
  for (const a of sheetTags) {
    const name = a.name ?? '';
    if (names.has(name.toLowerCase())) packageProblem('Workbook', `two sheets are named “${name}”`);
    names.add(name.toLowerCase());
    if (a.sheetId !== undefined && ids.has(a.sheetId))
      packageProblem('Workbook', `two sheets have the id ${a.sheetId}`);
    ids.add(a.sheetId ?? '');
    const id = Object.entries(a).find(([key]) => /(^|:)id$/.test(key) && key !== 'sheetId')?.[1];
    const rel = rels.find((candidate) => candidate.id === id);
    if (!rel) {
      packageProblem(
        'Workbook',
        `the sheet “${name}” points at “${id ?? ''}”, which is not a relationship`,
      );
      continue;
    }
    used.add(rel.id);
    const part = resolve(folderOf(workbook), rel.target);
    const kind = rel.type.slice(rel.type.lastIndexOf('/') + 1);
    const type = contentTypeOf(types, part) ?? '';
    if (kind === 'worksheet' && !type.endsWith('.worksheet+xml'))
      packageProblem(part, `the sheet “${name}” has the content type “${type}”, not a worksheet's`);
    if (kind === 'worksheet') sheets.push({ name, part });
  }
  for (const rel of rels)
    if (/\/(worksheet|chartsheet|dialogsheet)$/.test(rel.type) && !used.has(rel.id))
      packageProblem('Workbook', `the sheet part “${rel.target}” is in no sheet of the workbook`);
  const nameScopes = new Set<string>();
  for (const match of book.matchAll(/<(?:\w+:)?definedName\b([^>]*)>([^<]*)</g)) {
    const a = attributesOf(`<n${match[1]}>`);
    // a name once in each scope (the workbook, or a sheet), case aside
    const scope = `${(a.name ?? '').toLowerCase()}\u0000${a.localSheetId ?? ''}`;
    if (nameScopes.has(scope))
      packageProblem(
        'Workbook',
        `two names are “${a.name ?? ''}” in ${a.localSheetId === undefined ? 'the workbook' : `sheet ${a.localSheetId}`}`,
      );
    nameScopes.add(scope);
    if (match[2].includes('#REF!'))
      problems.push({
        kind: 'ref',
        where: 'Workbook',
        name: a.name,
        message: `#REF! in the name ${a.name ?? ''}: ${match[2]}`,
      });
    if (
      a.localSheetId !== undefined &&
      !(Number(a.localSheetId) >= 0 && Number(a.localSheetId) < sheetTags.length)
    )
      packageProblem(
        'Workbook',
        `the name ${a.name ?? ''} belongs to sheet ${a.localSheetId}, which there is not`,
      );
    for (const sheet of sheetsNamed(match[2].replace(/&apos;/g, "'").replace(/&amp;/g, '&')))
      if (!names.has(sheet))
        packageProblem(
          'Workbook',
          `the name ${a.name ?? ''} refers to a sheet “${sheet}” there is not`,
        );
  }
  const meta = rels.find((rel) => rel.type.endsWith('/sheetMetadata'));
  const metaXml = meta ? text(pkg, resolve(folderOf(workbook), meta.target)) : '';
  const count = (name: string): number =>
    Number(
      attributesOf(new RegExp(`<(?:\\w+:)?${name}\\b[^>]*>`).exec(metaXml)?.[0] ?? '').count ?? 0,
    );
  const metadata = { cm: count('cellMetadata'), vm: count('valueMetadata') };
  for (const cache of rels.filter(
    (rel) => rel.type.endsWith('/pivotCacheDefinition') && !rel.external,
  )) {
    const part = resolve(folderOf(workbook), cache.target);
    const cacheSource = /<(?:\w+:)?worksheetSource\b[^>]*>/.exec(text(pkg, part));
    const ref = cacheSource && attributesOf(cacheSource[0]).ref;
    const range = ref === undefined || ref === null ? null : rangeOf(ref);
    if (ref && (!range || range.r2 === range.r1))
      packageProblem(part, `the pivot cache's source ${ref} has no data row`);
  }
  // the tables of every sheet, for names across the workbook and structured references
  const tables: TableFacts[] = [];
  for (const { name, part } of sheets)
    for (const tableRel of relationships(pkg, part).filter(
      (r) => r.type.endsWith('/table') && !r.external,
    )) {
      const tablePart = resolve(folderOf(part), tableRel.target);
      if (!pkg.has(tablePart)) continue;
      const xml = text(pkg, tablePart);
      const a = attributesOf(/<(?:\w+:)?table\b[^>]*>/.exec(xml)?.[0] ?? '');
      const columns = [...xml.matchAll(/<(?:\w+:)?tableColumn\b[^>]*>/g)].map((m) =>
        unescape(attributesOf(m[0]).name ?? ''),
      );
      tables.push({
        part: tablePart,
        sheet: name,
        name: a.displayName ?? a.name ?? '',
        ref: rangeOf(a.ref ?? ''),
        header: Number(a.headerRowCount ?? 1),
        columns,
      });
      for (const message of tableProblems(xml, `${name} (${tablePart})`))
        packageProblem(name, message);
    }
  const tableNames = new Set<string>();
  const bySheet = new Map<string, TableFacts[]>();
  for (const table of tables) {
    const same = bySheet.get(table.sheet);
    if (same) same.push(table);
    else bySheet.set(table.sheet, [table]);
  }
  for (const table of tables) {
    const key = table.name.toLowerCase();
    if (tableNames.has(key)) packageProblem(table.sheet, `two tables are named “${table.name}”`);
    tableNames.add(key);
    facts.tables.set(key, new Set(table.columns.map((column) => column.toLowerCase())));
    const other = (bySheet.get(table.sheet) ?? []).find(
      (candidate) =>
        candidate !== table && candidate.ref && table.ref && overlap(candidate.ref, table.ref),
    );
    if (other && tables.indexOf(other) > tables.indexOf(table))
      packageProblem(table.sheet, `the tables ${table.name} and ${other.name} overlap`);
  }
  // a sheet's notes: one on each cell
  for (const { name, part } of sheets)
    for (const rel of relationships(pkg, part).filter(
      (r) => r.type.endsWith('/comments') && !r.external,
    )) {
      const refs = new Set<string>();
      for (const tag of text(pkg, resolve(folderOf(part), rel.target)).match(
        /<(?:\w+:)?comment\b[^>]*>/g,
      ) ?? []) {
        const ref = (attributesOf(tag).ref ?? '').toUpperCase();
        if (refs.has(ref)) packageProblem(name, `two notes are on ${ref}`);
        refs.add(ref);
      }
    }
  const strings = options.cells && tables.length ? sharedStrings(stringsXml) : [];
  for (const { name: sheet, part } of sheets) {
    const xml = text(pkg, part);
    problems.push(...sheetProblems(xml, sheet));
    for (const message of sheetShapeProblems(xml, sheet, facts)) packageProblem(sheet, message);
    if (!options.cells) continue;
    for (const message of cellProblems(xml, sheet, metadata)) packageProblem(sheet, message);
    problems.push(...cellValueProblems(xml, sheet, facts));
    for (const table of tables) {
      if (table.sheet !== sheet || !table.ref || table.header < 1) continue;
      const header = headerTexts(xml, table.ref.r1, strings);
      table.columns.forEach((column, i) => {
        const at = (table.ref as Range).c1 + i;
        const cell = header.get(at);
        // Excel reads a column's name from its header cell: none there, and it repairs the table
        if (cell === undefined)
          packageProblem(
            sheet,
            `the table ${table.name}'s column “${column}” has no header cell (${columnLetters(at)}${(table.ref as Range).r1})`,
          );
        else if (cell !== column)
          packageProblem(
            sheet,
            `the table ${table.name}'s column “${column}” has the header cell “${cell}”`,
          );
      });
    }
  }
  // a chart's series and a pivot table's source read cells as formulas do: #REF! where they are gone
  for (const part of pkg.names) {
    if (/^xl\/charts\/[^/]+\.xml$/i.test(part))
      for (const match of text(pkg, part).matchAll(/<(?:\w+:)?f>([^<]*#REF![^<]*)</g))
        problems.push({
          kind: 'ref',
          where: part,
          item: 'chart',
          message: `#REF! in a chart's series: ${match[1]}`,
        });
    if (/^xl\/pivotCache\/[^/]+\.xml$/i.test(part))
      for (const tag of text(pkg, part).match(/<(?:\w+:)?worksheetSource\b[^>]*>/g) ?? [])
        if ((attributesOf(tag).ref ?? '').includes('#REF!'))
          problems.push({
            kind: 'ref',
            where: part,
            item: 'pivot',
            message: `#REF! in a pivot table's source (${tag})`,
          });
  }
  return problems;
}

/** The shared strings' texts, rich text joined. */
function sharedStrings(xml: string): string[] {
  return [...xml.matchAll(/<(?:\w+:)?si\b[^>]*>([\s\S]*?)<\/(?:\w+:)?si>/g)].map((si) =>
    [...si[1].matchAll(/<(?:\w+:)?t\b[^>]*>([^<]*)<\/(?:\w+:)?t>/g)].map((t) => t[1]).join(''),
  );
}
