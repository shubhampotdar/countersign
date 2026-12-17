/**
 * Everything the engine does not model, merged three ways as a whole.
 *
 * The cell merge decides every cell, and the items merge decides names,
 * notes, data validation and conditional formats. Everything else a
 * workbook holds is written as Main has it: a table's definition, a chart,
 * a sheet's filter, page setup or frozen panes, the workbook's protection.
 * Without this, a change the draft made to one of them would vanish from the
 * merged file and no check would see it.
 *
 * Each such thing is a part of the package, or a block of a sheet or of the
 * workbook part outside what is modelled. For each:
 *  - only Main changed it, or neither, or both alike: the result has Main's
 *    (which the writer has already moved with Main's rows);
 *  - only the draft changed it: the result has the draft's. It is carried
 *    when the draft's positions are the merged file's (no row or column of
 *    the sheets it is about moved against the draft) and what it links to is
 *    the same on both sides; otherwise it is named, with Main's kept;
 *  - both changed it, differently: it is named, with Main's kept.
 * Then the written file is compared with what this rule expects, so a
 * difference nobody decided is named too. What is named goes into the
 * write's `lost` list and its notices, and the "Nothing is lost in writing"
 * check fails on the merged file for it (the merge result keeps it with the
 * file it wrote: common/written-faults.ts, `WrittenVerdicts`).
 *
 * Packages are compared as XML in a canonical form (attributes sorted,
 * namespace declarations, revision ids and whitespace between tags left
 * out), so a file Excel saved again is not a change in itself. View state
 * (the selected cell, the scroll position, the active sheet) is not a change.
 * A block's relationships are compared by what they point at, so a link's
 * target changed only in the relationships is a change; one to a web address
 * is carried with a relationship of its own. A row's settings (height,
 * hidden, grouping: row-attributes.ts) are merged the same way, row by row.
 * The workbook's calculation settings are merged as a block, the writer's
 * request that Excel recalculate on opening kept.
 */
import { createHash } from 'node:crypto';
import { recordsFormula } from './range-records';
import { isInternalTarget } from '../common/relationships';
import type { Package } from '../common/archive';
import type { Limits } from '../common/limits';
import { attributesOf, escapeXml, setAttribute, unescapeXml } from '../common/xml';
import { canonicalXml } from '../common/canonical-xml';
import { withoutSavedNoise } from '../common/saved-noise';
import { isOnlyStamp, withoutStamp, withoutStampProperties } from './stamp-noise';
import { readWorkbook } from './workbook-package';
import { reach } from './carry';
import { mergeTableNames } from './table-fields';
import { withNamesKept } from './name-clashes';
import { workbookParts } from './items-read';
import { folderOf, parseRelationships, relsPathFor, resolveTarget } from './package';
import { partKindName } from './parts';
import { must } from '../common/must';
import { colToLetters } from './a1';
import { movedRowSettings, rowSettings, withRowSettings } from './row-attributes';
import { columnSettings, movedColumnAttributes, withColumnAttributes } from './col-attributes';
import { cellFormatsOf } from './style-formats';
import { namedStylesChange, StyleImporter } from './styles';
import type { SheetTransform } from './formula';
import {
  axisMapFromOrigins,
  isIdentityAxis,
  keepsPositions,
  type MergePlan,
  type PlanSheet,
  type SourceSide,
} from './plan';
import { WorksheetText } from './sheet-xml';
import {
  columnSource,
  tablesOnSheet,
  type ColumnSource,
  type TableDefinition,
} from './table-columns';
import {
  extensionSplices,
  objectAnchorSplices,
  shiftComments,
  shiftPivotCache,
  shiftPivotTable,
  shiftTable,
} from './shift-parts';
import {
  sheetRangeSplices,
  shiftChartFormulas,
  shiftControlFormulas,
  shiftDrawingAnchors,
  shiftTableFormulas,
  type ShiftRefs,
} from './shift-refs';

/** A part's text as compared: save noise and the app's stamp left out; undefined when only the stamp was there. */
function stampless(name: string, text: string): string | undefined {
  const kept = withoutStampProperties(name, withoutSavedNoise(name, text));
  return isOnlyStamp(name, kept) ? undefined : canonicalXml(kept);
}

/** Parts the writers write from the model, or that are written afresh: not merged here. */
export const MODELLED_PART =
  /^(\[Content_Types\]\.xml|.*\.rels|xl\/styles\.xml|xl\/sharedStrings\.xml|xl\/calcChain\.xml|xl\/comments[^/]*\.xml|xl\/drawings\/[^/]*\.vml)$/i;

/** A sheet's notes: the writer writes their text (items-write.ts); the rest is merged here. */
export const COMMENTS_PART = /^xl\/comments[^/]*\.xml$/i;

/**
 * The shapes of a comments part's notes, as they read: each note's XML with
 * its text and cell left out and its author named, not numbered; and the
 * authors the notes name. A draft whose part holds a shape the base's does not
 * changed what the model does not hold: a note's formatting, or who wrote it.
 * How a part writes the same notes is not a change: a text's spacing kept
 * (xml:space, which the writer adds), or an author no note names (the
 * writer's own empty one) moving the others' numbers (the twelfth review,
 * should 7).
 */
export function noteShapes(pkg: Package, name: string): Set<string> | undefined {
  const bytes = pkg.content(name);
  if (!bytes) return undefined;
  const raw = UTF8.decode(bytes).replace(/^\uFEFF/, '');
  // each author by name, as the list numbers them
  const list = /<(?:\w+:)?authors\b[^>]*>([\s\S]*?)<\/(?:\w+:)?authors>/.exec(raw)?.[1] ?? '';
  const authors = [
    ...list.matchAll(
      /<(?:\w+:)?author\b[^>]*>([\s\S]*?)<\/(?:\w+:)?author>|<(?:\w+:)?author\b[^>]*\/>/g,
    ),
  ].map((match) => match[1] ?? '');
  const named = new Set<string>();
  const xml = canonicalXml(
    raw
      .replace(/<(?:\w+:)?authors\b[^>]*>[\s\S]*?<\/(?:\w+:)?authors>|<(?:\w+:)?authors\s*\/>/, '')
      .replace(/\sauthorId="(\d+)"/g, (_, id: string) => {
        const author = authors[Number(id)] ?? `#${id}`;
        named.add(author);
        // the name is element text as written, which may hold a quote: escaped as an attribute
        return ` author="${escapeXml(unescapeXml(author))}"`;
      })
      // a text's spacing rule says something only of a text with spaces it could drop
      .replace(
        /(<(?:\w+:)?t\b)([^>]*)>([^<]*)(<\/(?:\w+:)?t>)/g,
        (_, open: string, attributes: string, text: string, close: string) =>
          `${open}${/^\s|\s$|\s\s|[\t\n\r]/.test(text) ? attributes : attributes.replace(/\sxml:space="[^"]*"/, '')}>${close}`,
      )
      .replace(/\sref="[^"]*"/g, ''),
  );
  return new Set([
    `authors:${[...named].toSorted().join('\u0000')}`,
    ...[...xml.matchAll(/<(?:\w+:)?comment\b[\s\S]*?<\/(?:\w+:)?comment>/g)].map(
      (match) => match[0],
    ),
  ]);
}

/** A worksheet's children, in the order the file format requires them. */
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

/**
 * A worksheet's blocks that are modelled (cells, merged ranges, rules) or
 * point at parts merged on their own (drawings, tables): not merged here.
 */
export const SHEET_MODELLED = new Set([
  'dimension',
  'sheetData',
  'conditionalFormatting',
  'dataValidations',
  'drawing',
  'legacyDrawing',
  'tableParts',
]);

/** The sheet blocks the block merge leaves alone: the modelled ones, and the columns (merged column by column). */
const COLS_MERGED = new Set([...SHEET_MODELLED, 'cols']);

/** A style number as the format it is in `whole` (a file's formats); a row's or column's 0 as none. */
const formatIn =
  (whole: string[]) =>
  (index: number): string =>
    index === 0 ? '' : (whole[index] ?? `#${index}`);

/** A row's settings with its style as the format it is: what the three-way compares. */
const rowKey = (settings: string, style: (index: number) => string): string =>
  settings.replace(/(^| )s=(\d+)/, (_, lead: string, s: string) => `${lead}s=${style(Number(s))}`);

/** Columns as letters, the first three and how many more. */
function columnList(cols: number[]): string {
  const letters = cols.toSorted((a, b) => a - b).map(colToLetters);
  return letters.length <= 3
    ? letters.join(', ')
    : `${letters.slice(0, 3).join(', ')} and ${letters.length - 3} more`;
}

/** The workbook part's children, in order. */
const WORKBOOK_ORDER = [
  'fileVersion',
  'fileSharing',
  'workbookPr',
  'AlternateContent',
  'revisionPtr',
  'workbookProtection',
  'bookViews',
  'sheets',
  'functionGroups',
  'externalReferences',
  'definedNames',
  'calcPr',
  'oleSize',
  'customWorkbookViews',
  'pivotCaches',
  'smartTagPr',
  'smartTagTypes',
  'webPublishing',
  'fileRecoveryPr',
  'webPublishObjects',
  'extLst',
];

/**
 * The workbook part's blocks that are modelled (sheets, names), written by
 * the writer (calculation settings), or are the application's own record
 * (the version that saved it, the folder it was saved in, the windows open).
 */
export const WORKBOOK_MODELLED = new Set([
  'fileVersion',
  'AlternateContent',
  'revisionPtr',
  'bookViews',
  'sheets',
  'definedNames',
  'fileRecoveryPr',
]);

/** The styles part's children, in order. */
const STYLES_ORDER = [
  'numFmts',
  'fonts',
  'fills',
  'borders',
  'cellStyleXfs',
  'cellXfs',
  'cellStyles',
  'dxfs',
  'tableStyles',
  'colors',
  'extLst',
];

/**
 * The styles part's blocks the writer writes: the formats cells and rules
 * use, imported from the draft as its cells need them (styles.ts). The rest
 * (named cell styles, default table and pivot styles, the palette, slicer
 * and timeline styles) no cell shows, and is merged here.
 */
export const STYLES_MODELLED = new Set(['numFmts', 'fonts', 'fills', 'borders', 'cellXfs', 'dxfs']);

export const STYLES_PART = 'xl/styles.xml';

/** Extensions of a sheet that the items merge writes: extended data validation and conditional formats. */
const MODELLED_EXTENSIONS = new Set([
  '{78C0D931-6437-407d-A8EE-F0AAD7539E65}',
  '{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}',
]);

/**
 * The blocks the writer writes from the model that the merge still compares
 * as blocks, for what the model does not see: the defined names (a name's
 * comment), a sheet's rules and validation (and their extended forms), the
 * styles' formats.
 */
const FAST_FORWARD =
  /^(definedNames|conditionalFormatting|dataValidations|ext:\{78C0D931-6437-407d-A8EE-F0AAD7539E65\}|ext:\{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF\}|numFmts|fonts|fills|borders|cellXfs|dxfs)(#\d+)?$/;

/** The item of each style list, whose place is its number. */
/** The items of a style list, each whole, in order. */
function styleItems(text: string | undefined, key: string): string[] {
  const item = STYLE_ITEM[key];
  if (!text || !item) return [];
  return [
    ...text.matchAll(
      new RegExp(`<(?:\\w+:)?${item}\\b[^>]*?(?:/>|>[\\s\\S]*?</(?:\\w+:)?${item}>)`, 'g'),
    ),
  ].map((match) => match[0]);
}

const STYLE_ITEM: Record<string, string> = {
  numFmts: 'numFmt',
  fonts: 'font',
  fills: 'fill',
  borders: 'border',
  cellXfs: 'xf',
  dxfs: 'dxf',
};

/** A row's style index, from its settings as `rowSettings` gives them ('' for none). */
const styleOf = (settings: string): string => /(?:^| )s=(\S+)/.exec(settings)?.[1] ?? '';

/** What a block is, as a person would call it. */
export const BLOCK_NAMES: Record<string, string> = {
  sheetPr: 'sheet properties (tab colour, outline settings)',
  sheetViews: 'view settings (frozen panes, zoom, gridlines)',
  sheetFormatPr: 'default row height and column width',
  cols: 'column widths and hidden columns',
  sheetCalcPr: 'calculation setting',
  sheetProtection: 'sheet protection',
  protectedRanges: 'protected ranges',
  scenarios: 'scenarios',
  autoFilter: 'filter',
  sortState: 'sort settings',
  dataConsolidate: 'data consolidation settings',
  customSheetViews: 'custom views',
  phoneticPr: 'phonetic settings',
  hyperlinks: 'hyperlinks',
  printOptions: 'print options',
  pageMargins: 'page margins',
  pageSetup: 'page setup',
  headerFooter: 'print header and footer',
  rowBreaks: 'page breaks',
  colBreaks: 'page breaks between columns',
  customProperties: 'custom sheet properties',
  cellWatches: 'watched cells',
  ignoredErrors: 'ignored error markers',
  smartTags: 'smart tags',
  legacyDrawingHF: 'pictures in the print header',
  drawingHF: 'pictures in the print header',
  picture: 'background picture',
  oleObjects: 'embedded objects',
  controls: 'form controls',
  webPublishItems: 'web publishing settings',
  fileSharing: 'file sharing settings',
  workbookPr: 'workbook settings',
  definedNames: 'defined names',
  conditionalFormatting: 'conditional formats',
  dataValidations: 'data validation',
  numFmts: 'number formats',
  fonts: 'fonts',
  fills: 'fills',
  borders: 'borders',
  cellXfs: 'cell formats',
  dxfs: 'formats of conditional formats',
  mergeCells: 'merged cells',
  cellStyleXfs: 'named cell styles',
  cellStyles: 'named cell styles',
  tableStyles: 'table styles and the default table style',
  colors: 'colour palette',
  calcPr: 'calculation settings (iteration, precision as displayed, manual calculation)',
  workbookProtection: 'workbook protection',
  functionGroups: 'function groups',
  externalReferences: 'links to other workbooks',
  oleSize: 'embedding size',
  customWorkbookViews: 'custom views',
  pivotCaches: 'pivot table caches',
  smartTagPr: 'smart tag settings',
  smartTagTypes: 'smart tag types',
  webPublishing: 'web publishing settings',
  webPublishObjects: 'web publishing settings',
};

/** Known extensions, by uri. */
export const EXTENSION_NAMES: Record<string, string> = {
  '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}': 'sparklines',
  '{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}': 'slicers',
  '{A8765BA9-456A-4dab-B4F3-ACF838C121DE}': 'slicers',
  '{7E03D99C-DC04-49d9-9315-930204A7B6E9}': 'timelines',
  '{BBE1A952-AA13-448e-AADC-164F8A28A991}': 'slicer caches',
  '{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}': 'timeline caches',
  '{876F7934-8845-4945-9796-88D515C7AA90}': 'pivot caches (extended)',
  '{79F54976-1DA5-4618-B147-4CDE4B953A38}': 'workbook settings (extended)',
  '{140A7094-0E35-4892-8432-C4D2E57EDEB5}': 'workbook settings (extended)',
  '{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}': 'data model settings',
  '{DE250136-89BD-433C-8126-D09CA5730AF9}': 'data model settings',
  '{FCE2AD5D-F65C-4FA6-A056-5C36A1767C68}': 'data model',
  '{2946ED86-A175-432a-8AC1-64E0C546D7DE}': 'protected ranges (extended)',
};

/** One block of a part: its key (local name, or ext:uri), its text and where it is. */
export interface Block {
  key: string;
  local: string;
  text: string;
  start: number;
  end: number;
}

/** A thing that both sides could change: its expected side, and what it is called. */
interface Verdict {
  what: string;
  /** the side the result should hold */
  want: 'main' | 'draft';
  canonicalWanted: string;
}

export interface UnmodelledInput {
  base: Package;
  main: Package;
  draft: Package;
  /** the file the writer wrote */
  written: Buffer;
  writer: 'patch' | 'rebuild';
  /** parts the writer changed (they hold Main's, moved) */
  touched: readonly string[];
  plan: MergePlan;
  limits: Limits;
}

export interface UnmodelledOutcome {
  buffer: Buffer;
  /** what the draft changed that the result does not hold, each saying which side was kept */
  unmerged: string[];
  /** the draft's changes carried into the result */
  carried: string[];
  /** the parts changed to carry them */
  touchedParts: string[];
  /** the draft's change to a calculation setting that changes values (precision as displayed, iteration) was carried */
  calculationChanged?: true;
}

/** The calculation settings that change what a formula's value is: precision as displayed and iteration. */
function valueSettings(calcPr: string | undefined): string {
  const tag = /<(?:\w+:)?calcPr\b[^>]*>/.exec(calcPr ?? '')?.[0] ?? '';
  const of = (name: string, fallback: string): string =>
    new RegExp(`\\s${name}="([^"]*)"`)
      .exec(tag)?.[1]
      ?.replace(/^true$/, '1')
      .replace(/^false$/, '0') ?? fallback;
  return [
    of('fullPrecision', '1'),
    of('iterate', '0'),
    of('iterateCount', '100'),
    of('iterateDelta', '0.001'),
  ].join(' ');
}

/** Whether a workbookPr element counts dates from 1904. */
const counts1904 = (workbookPr: string | undefined): boolean =>
  /\sdate1904="(?:1|true)"/.test(/<(?:\w+:)?workbookPr\b[^>]*>/.exec(workbookPr ?? '')?.[0] ?? '');

const UTF8 = new TextDecoder('utf-8');

export function textOf(pkg: Package, name: string): string | undefined {
  const bytes = pkg.content(name);
  return bytes ? UTF8.decode(bytes).replace(/^﻿/, '') : undefined;
}

export { canonicalXml };

/** View state, which is not a change: the selected cell, the scroll position, the selected sheet. */
function withoutViewState(text: string): string {
  return text
    .replace(/<(?:\w+:)?selection\b[^>]*\/>/g, '')
    .replace(/<(?:\w+:)?selection\b[^>]*>[\s\S]*?<\/(?:\w+:)?selection>/g, '')
    .replace(/\s(topLeftCell|tabSelected|activeCell|activePane)="[^"]*"/g, '');
}

/** The top-level children of a part's root element, and where the root opens and closes. */
function topLevel(
  xml: string,
): { blocks: Block[]; rootOpen: string; rootEnd: number; close: number } | null {
  const tag =
    /<(\/?)([A-Za-z_][\w.:-]*)\b[^>]*?(\/?)>|<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[[\s\S]*?\]\]>/g;
  const blocks: Block[] = [];
  let depth = 0;
  let rootOpen = '';
  let rootEnd = -1;
  let close = -1;
  let current: { local: string; start: number } | null = null;
  for (let match = tag.exec(xml); match; match = tag.exec(xml)) {
    if (match[2] === undefined) continue;
    const [whole, closing, name, selfClosing] = match;
    const local = name.replace(/^.*:/, '');
    if (closing) {
      depth--;
      if (depth === 1 && current) {
        const end = match.index + whole.length;
        blocks.push(blockOf(xml, current.local, current.start, end));
        current = null;
      }
      if (depth === 0) close = match.index;
      continue;
    }
    if (depth === 0) {
      rootOpen = whole;
      rootEnd = match.index + whole.length;
      depth = 1;
      continue;
    }
    if (depth === 1) {
      if (selfClosing) blocks.push(blockOf(xml, local, match.index, match.index + whole.length));
      else {
        current = { local, start: match.index };
        // its content changes no depth: the scan goes on at its end
        const end = closingOf(xml, name, tag.lastIndex);
        if (end >= 0) tag.lastIndex = end;
      }
    }
    if (!selfClosing) depth++;
  }
  if (close < 0) return null;
  return { blocks, rootOpen, rootEnd, close };
}

const isXmlSpace = (code: number): boolean =>
  code === 0x20 || code === 0x09 || code === 0x0a || code === 0x0d;

/**
 * Where the element `name` opened just before `from` closes, when nothing
 * between can hide or open an element of that name (a comment, CDATA, a
 * processing instruction, another `name`): its content is then balanced, so
 * `topLevel` need not read it tag by tag. -1 when it must. A worksheet's
 * `sheetData` at the merge budget is a million and a half tags, read so for
 * each version written (bar case merge-budget-rebuild).
 */
function closingOf(xml: string, name: string, from: number): number {
  const close = `</${name}`;
  const at = xml.indexOf(close, from);
  if (at < 0) return -1;
  const after = xml.charCodeAt(at + close.length);
  if (after !== 0x3e && !isXmlSpace(after)) return -1;
  // what lies between, read without a copy
  const inner = xml.slice(from, at);
  if (inner.includes('<!--') || inner.includes('<![CDATA[') || inner.includes('<?')) return -1;
  const open = `<${name}`;
  for (let found = inner.indexOf(open); found >= 0; found = inner.indexOf(open, found + 1)) {
    const next = inner.charCodeAt(found + open.length);
    if (next === 0x3e || next === 0x2f || isXmlSpace(next) || Number.isNaN(next)) return -1;
  }
  return at;
}

function blockOf(xml: string, local: string, start: number, end: number): Block {
  return { key: local, local, text: xml.slice(start, end), start, end };
}

/** A part's blocks by key, extension lists split into their extensions. */
export function blocksByKey(
  xml: string,
  modelled: Set<string>,
  /** the extensions the items merge writes too */
  all = false,
): Map<string, Block> | null {
  const top = topLevel(xml);
  if (!top) return null;
  const out = new Map<string, Block>();
  for (const block of top.blocks) {
    if (modelled.has(block.local)) continue;
    if (block.local === 'extLst') {
      for (const ext of block.text.matchAll(
        /<(?:\w+:)?ext\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:\w+:)?ext>)/g,
      )) {
        const uri = attributesOf(/<[^>]*>/.exec(ext[0])?.[0] ?? '').uri ?? '';
        if (MODELLED_EXTENSIONS.has(uri) && !all) continue;
        const start = block.start + (ext.index ?? 0);
        // the same extension twice: each by its place
        let key = `ext:${uri}`;
        for (let n = 2; out.has(key); n++) key = `ext:${uri}#${n}`;
        out.set(key, {
          key,
          local: 'ext',
          text: ext[0],
          start,
          end: start + ext[0].length,
        });
      }
      continue;
    }
    // a repeated block (rare outside the modelled ones): each by its place
    let key = block.local;
    for (let n = 2; out.has(key); n++) key = `${block.local}#${n}`;
    out.set(key, { ...block, key });
  }
  return out;
}

/** What a block says, the writer's own marks aside (the request to recalculate, the version that calculated). */
function withoutWriterState(local: string, text: string): string {
  if (local === 'sheetViews') return withoutViewState(text);
  if (local === 'calcPr') return text.replace(/\s(fullCalcOnLoad|calcId)="[^"]*"/g, '');
  return text;
}

/** Relationship ids in a block, each replaced by what it points at. */
const LINK_ID = /\b(r:(?:id|embed|link|pict))="([^"]*)"/g;

/**
 * XML text with each relationship id replaced by what it points at (`linksOf`), escaped
 * as an attribute value: a web address holds `&` and may hold `<` or `"`, and the text is
 * read as XML again (the real-file check, r17, F4: the diff could not read the sheet it built
 * from a hyperlink to `…%3D%3D&sdata=…`). An id with no relationship stays as written.
 */
export function linksResolved(text: string, links: Map<string, string>): string {
  return text.replace(LINK_ID, (whole, name: string, id: string) => {
    const target = links.get(unescapeXml(id));
    return target === undefined ? whole : `${name}="${escapeXml(target)}"`;
  });
}

export const canonicalBlock = (block: Block | undefined, links?: Map<string, string>): string =>
  block
    ? canonicalXml(
        withoutWriterState(block.local, links ? linksResolved(block.text, links) : block.text),
      )
    : '';

/** A part's relationships by id, each as what it points at: its type, and its target (a part's resolved path). */
export function linksOf(pkg: Package, part: string): Map<string, string> {
  const text = textOf(pkg, relsPathFor(part));
  const out = new Map<string, string>();
  if (!text) return out;
  for (const rel of parseRelationships(text))
    out.set(
      rel.id,
      `${rel.type}|${!isInternalTarget(rel.mode) ? `external ${rel.target}` : resolveTarget(folderOf(part), rel.target)}`,
    );
  return out;
}

/**
 * The draft's block with each of its links to a web address (a hyperlink)
 * given a relationship of its own in the merged part, `added` collecting
 * them; null when it links to anything else, which is not carried.
 */
function relinked(
  text: string,
  draftRels: string,
  resultRels: string,
  added: string[],
): string | null {
  const taken = new Set(parseRelationships(resultRels).map((rel) => rel.id));
  for (const id of added.map((rel) => attributesOf(rel).Id)) taken.add(id);
  let failed = false;
  const out = text.replace(LINK_ID, (whole, name: string, id: string) => {
    const rel = [...draftRels.matchAll(/<(?:\w+:)?Relationship\b[^>]*>/g)]
      .map((match) => match[0])
      .find((tag) => attributesOf(tag).Id === id);
    if (!rel || isInternalTarget(attributesOf(rel).TargetMode)) {
      failed = true;
      return whole;
    }
    let fresh = 'rIdMerged1';
    for (let n = 2; taken.has(fresh); n++) fresh = `rIdMerged${n}`;
    taken.add(fresh);
    added.push(
      rel
        .replace(/\bId="[^"]*"/, `Id="${fresh}"`)
        .replace(/\s*>$/, '/>')
        .replace(/\/\/>$/, '/>'),
    );
    return `${name}="${fresh}"`;
  });
  return failed ? null : out;
}

/** A part's content hash, to compare parts that are not XML. */
const hashOf = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

/** The part's relationships in a canonical form ('' when it has none); `only` picks those to web addresses or to parts. */
export function relsKey(pkg: Package, part: string, only?: 'external' | 'internal'): string {
  const text = textOf(pkg, relsPathFor(part));
  if (!text) return '';
  return parseRelationships(text)
    .filter((rel) => !only || !isInternalTarget(rel.mode) === (only === 'external'))
    .map(
      (rel) =>
        `${rel.id} ${rel.type} ${rel.mode ?? ''} ${!isInternalTarget(rel.mode) ? rel.target : resolveTarget(folderOf(part), rel.target)}`,
    )
    .toSorted()
    .join('\n');
}

/** A part as a person would call it. */
export function partName(pkg: Package, name: string): string {
  const kind = partKindName(name) ?? 'part';
  if (/^xl\/tables\//i.test(name)) {
    const tag = /<(?:\w+:)?table\b[^>]*>/.exec(textOf(pkg, name) ?? '')?.[0];
    const display = tag && attributesOf(tag).displayName;
    if (display) return `the ${kind} “${display}” (${name})`;
  }
  return `the ${kind} ${name}`;
}

const TABLE_PART = /^xl\/tables\/[^/]+\.xml$/i;
const PIVOT_CACHE = /^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/i;
const REFRESH_ON_LOAD = /<(?:\w+:)?pivotCacheDefinition\b[^>]*\srefreshOnLoad="(?:1|true)"/;

/**
 * The draft's pivot cache, carried, still refreshed on opening when the
 * writer marked Main's so (its source moved with rows or columns): the draft
 * saved it before a refresh, and without the mark Excel would show the
 * fields and figures as they were until someone refreshes.
 */
function refreshKept(
  name: string,
  carried: string,
  written: Uint8Array | undefined,
  mainBytes: Uint8Array | undefined,
): string {
  if (!PIVOT_CACHE.test(name) || !written || REFRESH_ON_LOAD.test(carried)) return carried;
  const marked = (bytes: Uint8Array | undefined) =>
    bytes !== undefined && REFRESH_ON_LOAD.test(UTF8.decode(bytes));
  if (!marked(written) || marked(mainBytes)) return carried;
  const tag = /<(?:\w+:)?pivotCacheDefinition\b[^>]*>/.exec(carried);
  if (!tag) return carried;
  return (
    carried.slice(0, tag.index) +
    setAttribute(tag[0], 'refreshOnLoad', '1') +
    carried.slice(tag.index + tag[0].length)
  );
}

/** Each package's parts, by the sheets (by name) whose relationships reach them: worked out once a package. */
const reachedBy = new WeakMap<Package, Map<string, Set<string>>>();

/** The sheets (by name) whose relationships reach a part, in a package. */
export function owners(pkg: Package, part: string, sheets: Map<string, string>): Set<string> {
  let index = reachedBy.get(pkg);
  if (!index) {
    index = new Map();
    for (const [name, path] of sheets) {
      const reached = new Set<string>();
      reach(pkg, path, reached);
      for (const reachedPart of reached) {
        const set = index.get(reachedPart) ?? new Set<string>();
        set.add(name);
        index.set(reachedPart, set);
      }
    }
    reachedBy.set(pkg, index);
  }
  return index.get(part) ?? new Set();
}

export async function mergeUnmodelled(input: UnmodelledInput): Promise<UnmodelledOutcome> {
  const { base, main, draft, limits } = input;
  const unmerged: string[] = [];
  const carried: string[] = [];
  const touchedParts: string[] = [];
  let calculationChanged = false;
  const verdicts = new Map<string, Verdict>();
  const result = readWorkbook(input.written, limits);
  const baseParts = workbookParts(base, limits);
  const mainParts = workbookParts(main, limits);
  const draftParts = workbookParts(draft, limits);
  const resultParts = workbookParts(result, limits);
  if (!baseParts || !mainParts || !draftParts || !resultParts)
    return { buffer: input.written, unmerged, carried, touchedParts: [] };
  const rebuilt = input.writer === 'rebuild';
  // each side's tables on a sheet whose columns moved: a column one side inserted inside a table
  // is in the other's, moved, as that side defined it
  const tables = new Map<PlanSheet, Partial<Record<SourceSide, TableDefinition[]>>>();
  for (const planSheet of input.plan?.sheets ?? []) {
    if ((['base', 'main', 'branch'] as const).every((side) => keepsPositions(planSheet.cols, side)))
      continue;
    const on = (pkg: Package, parts: Map<string, string>, name: string | undefined) => {
      const path = name === undefined ? undefined : parts.get(name);
      return path === undefined ? [] : tablesOnSheet(pkg, path, limits.depth);
    };
    tables.set(planSheet, {
      base: on(base, baseParts.sheets, planSheet.baseName),
      main: on(main, mainParts.sheets, planSheet.mainName),
      branch: on(draft, draftParts.sheets, planSheet.branchName),
    });
  }
  const moves = {
    base: new Moves(input.plan, 'base', limits.depth, tables),
    main: new Moves(input.plan, 'main', limits.depth, tables),
    branch: new Moves(input.plan, 'branch', limits.depth, tables),
  };
  const zip = result.jszip();
  let changed = false;

  // parts only sheets the merge deleted reach are gone with them
  const keptMain = new Set(
    input.plan.sheets.flatMap((sheet) => (sheet.mainName ? [sheet.mainName] : [])),
  );
  const goneWithSheets = new Set<string>();
  for (const [name, path] of mainParts.sheets)
    if (!keptMain.has(name)) reach(main, path, goneWithSheets);
  const keptDraft = new Set(
    input.plan.sheets.flatMap((sheet) => (sheet.branchName ? [sheet.branchName] : [])),
  );
  const draftGone = new Set<string>();
  for (const [name, path] of draftParts.sheets)
    if (!keptDraft.has(name)) reach(draft, path, draftGone);
  const sheetPaths = new Set([
    ...baseParts.sheets.values(),
    ...mainParts.sheets.values(),
    ...draftParts.sheets.values(),
  ]);

  // the parts
  const names = new Set([...base.names, ...main.names, ...draft.names]);
  for (const name of [...names].toSorted()) {
    if (name.endsWith('/') || MODELLED_PART.test(name) || sheetPaths.has(name)) continue;
    if (name === baseParts.workbook || name === mainParts.workbook || name === draftParts.workbook)
      continue;
    if (goneWithSheets.has(name) || draftGone.has(name)) continue;
    // each side's part as it reads in the merged file's positions: a move alone is no change
    const xml = /\.(xml|vml)$/i.test(name);
    const movedPart = (
      pkg: Package,
      sideMoves: Moves,
      sheets: Map<string, string>,
    ): Moved | undefined => {
      const bytes = pkg.content(name);
      if (!bytes) return undefined;
      if (!xml) return { text: '', exact: true };
      return sideMoves.part(name, UTF8.decode(bytes).replace(/^﻿/, ''), pkg, sheets);
    };
    // with where it points outside the file: a linked workbook's path lives in its relationships
    const key = (pkg: Package, moved: Moved | undefined): string | undefined => {
      if (!moved) return undefined;
      // what every save changes is not a change (the time of the last save, the statistics), nor
      // is the app's stamp on a copy it gave out: a part holding only that reads as no part
      const text = xml
        ? withoutStampProperties(name, withoutSavedNoise(name, moved.text))
        : undefined;
      if (text !== undefined && isOnlyStamp(name, text)) return undefined;
      const own =
        text !== undefined ? canonicalXml(text) : hashOf(must(pkg.content(name), 'the part'));
      const outside = relsKey(pkg, name, 'external');
      return outside ? `${own}\n${outside}` : own;
    };
    const draftMoved = movedPart(draft, moves.branch, draftParts.sheets);
    const mainMoved = movedPart(main, moves.main, mainParts.sheets);
    const [b, m, d] = [
      key(base, movedPart(base, moves.base, baseParts.sheets)),
      key(main, mainMoved),
      key(draft, draftMoved),
    ];
    if (d === b || d === m) {
      // Main's, as the merged file has it: a part the writer copied as it was, which the merge's
      // moves change (a renamed sheet in a table's formulas), gets the moved text
      const mainBytes = main.content(name);
      const written = result.content(name);
      if (
        xml &&
        mainMoved?.exact &&
        mainBytes &&
        written &&
        Buffer.from(written).equals(Buffer.from(mainBytes)) &&
        mainMoved.text !== UTF8.decode(mainBytes).replace(/^\uFEFF/, '')
      ) {
        zip.file(name, mainMoved.text);
        touchedParts.push(name);
        changed = true;
      }
      if (m !== undefined)
        verdicts.set(name, { what: partName(main, name), want: 'main', canonicalWanted: m });
      continue;
    }
    const what = partName(d === undefined ? main : draft, name);
    // both changed it, the draft only in when the file was first saved, which a program writing
    // a file anew sets to that moment: nothing of the draft's to keep, so Main's stands, unnamed
    if (m !== b && m !== undefined && xml && draftMoved && mainMoved) {
      // with where it points outside the file, as the key has it
      const created = (pkg: Package, moved: Moved): string =>
        `${canonicalXml(withoutStamp(name, withoutSavedNoise(name, moved.text)))}\n${relsKey(pkg, name, 'external')}`;
      const baseMoved = movedPart(base, moves.base, baseParts.sheets);
      const draftOwn = created(draft, draftMoved);
      if (
        draftOwn === created(main, mainMoved) ||
        (baseMoved !== undefined && draftOwn === created(base, baseMoved))
      ) {
        verdicts.set(name, { what: partName(main, name), want: 'main', canonicalWanted: m });
        continue;
      }
    }
    // a table both changed, the draft only its names: each name three ways (table-fields.ts)
    if (m !== b && xml && TABLE_PART.test(name) && draftMoved && mainMoved) {
      const baseText = movedPart(base, moves.base, baseParts.sheets)?.text;
      const written = result.content(name);
      const writtenText = written && UTF8.decode(written).replace(/^\uFEFF/, '');
      const merged =
        baseText !== undefined && writtenText
          ? mergeTableNames(baseText, mainMoved.text, draftMoved.text, writtenText)
          : null;
      if (merged !== null) {
        if (merged !== writtenText) {
          zip.file(name, merged);
          touchedParts.push(name);
          changed = true;
          carried.push(`the names in ${what}`);
        }
        continue;
      }
    }
    if (m !== b) {
      unmerged.push(`The draft’s change to ${what}, which Main also changed: Main’s is kept.`);
      continue;
    }
    if (m === undefined || d === undefined) {
      unmerged.push(
        d === undefined
          ? `The draft removed ${what}: Main’s is kept, as removing a part is not merged.`
          : `The draft added ${what}: it is not in the merged file, as adding a part is not merged.`,
      );
      continue;
    }
    const why = rebuilt
      ? 'the file was rebuilt'
      : !draftMoved?.exact
        ? 'rows or columns it is about moved, and the engine cannot move it with them'
        : relsKey(main, name, 'internal') !== relsKey(draft, name, 'internal')
          ? 'what it links to differs between the two'
          : !result.has(name)
            ? 'the merged file does not have it'
            : null;
    if (why) {
      unmerged.push(
        `The draft’s change to ${what} is not in the merged file (${why}): Main’s is kept.`,
      );
      continue;
    }
    // the draft's own stamp is its copy's, not a change: never carried (the thirteenth review, F)
    const carriedText =
      xml && draftMoved ? withoutStampProperties(name, draftMoved.text) : undefined;
    const kept =
      carriedText === undefined
        ? undefined
        : refreshKept(name, carriedText, result.content(name), main.content(name));
    zip.file(name, kept ?? must(draft.content(name), 'the part'));
    touchedParts.push(name);
    // where it points outside the file, as the draft has it (its links to parts are Main's, the same)
    if (relsKey(main, name, 'external') !== relsKey(draft, name, 'external')) {
      zip.file(relsPathFor(name), must(textOf(draft, relsPathFor(name)), 'the relationships'));
      touchedParts.push(relsPathFor(name));
    }
    changed = true;
    carried.push(what);
    // the draft's, with the writer's mark to refresh on opening kept
    const wanted = kept === carriedText ? d : key(draft, { text: kept ?? '', exact: true });
    verdicts.set(name, { what, want: 'draft', canonicalWanted: wanted ?? d });
  }

  // a table or column name a clash gave back to the starting point's, whichever side's part was written
  for (const name of [...names].toSorted()) {
    if (!input.plan.namesKept?.length || !TABLE_PART.test(name)) continue;
    const text = await zip.file(name)?.async('string');
    if (text === undefined) continue;
    const kept = withNamesKept(text.replace(/^\uFEFF/, ''), input.plan.namesKept);
    if (kept === text.replace(/^\uFEFF/, '')) continue;
    zip.file(name, kept);
    if (!touchedParts.includes(name)) touchedParts.push(name);
    // the conflict decided it, not the rule the verdict holds the part to
    verdicts.delete(name);
    changed = true;
  }

  // the notes: their text is the writer's, their formatting and authors are carried or named
  const sameCells = input.plan.sheets.every(
    (sheet) =>
      isIdentityAxis(sheet.rows, 'main') &&
      isIdentityAxis(sheet.cols, 'main') &&
      isIdentityAxis(sheet.rows, 'branch') &&
      isIdentityAxis(sheet.cols, 'branch'),
  );
  for (const name of [...names].toSorted()) {
    if (!COMMENTS_PART.test(name) || goneWithSheets.has(name) || draftGone.has(name)) continue;
    const [b, d] = [noteShapes(base, name), noteShapes(draft, name)];
    if (!b || !d || [...d].every((shape) => b.has(shape))) continue;
    const what = `the formatting or authors of the notes (${name})`;
    const canonical = (pkg: Package): string =>
      canonicalXml(UTF8.decode(pkg.content(name) ?? new Uint8Array()));
    const why = rebuilt
      ? 'the file was rebuilt'
      : canonical(main) !== canonical(base)
        ? 'Main also changed the notes'
        : !sameCells
          ? 'rows or columns moved'
          : relsKey(main, name, 'internal') !== relsKey(draft, name, 'internal')
            ? 'what they link to differs between the two'
            : !result.has(name)
              ? 'the merged file does not have them'
              : null;
    if (why) {
      unmerged.push(
        `The draft’s change to ${what} is not in the merged file (${why}): Main’s is kept, with the draft’s note text.`,
      );
      continue;
    }
    zip.file(name, must(draft.content(name), 'the part'));
    touchedParts.push(name);
    changed = true;
    carried.push(what);
  }

  // the blocks of each sheet, and of the workbook part (which hold no cell positions)
  const pairs: Array<{
    what: string;
    paths: [string, string, string, string];
    names?: [string, string, string];
    order: string[];
    modelled: Set<string>;
  }> = [];
  for (const sheet of input.plan.sheets) {
    if (!sheet.baseName || !sheet.mainName || !sheet.branchName) continue;
    const paths = [
      baseParts.sheets.get(sheet.baseName),
      mainParts.sheets.get(sheet.mainName),
      draftParts.sheets.get(sheet.branchName),
      resultParts.sheets.get(sheet.name),
    ];
    if (paths.some((path) => path === undefined)) continue;
    pairs.push({
      what: `on “${sheet.name}”`,
      paths: paths as [string, string, string, string],
      names: [sheet.baseName, sheet.mainName, sheet.branchName],
      order: SHEET_ORDER,
      // the columns are merged column by column, below
      modelled: COLS_MERGED,
    });
  }
  // the styles first: the rows' and columns' styles are brought into what they become
  if ([base, main, draft, result].every((pkg) => pkg.has(STYLES_PART)))
    pairs.unshift({
      what: 'of the styles',
      paths: [STYLES_PART, STYLES_PART, STYLES_PART, STYLES_PART],
      order: STYLES_ORDER,
      modelled: STYLES_MODELLED,
    });
  pairs.push({
    what: 'of the workbook',
    paths: [baseParts.workbook, mainParts.workbook, draftParts.workbook, resultParts.workbook],
    order: WORKBOOK_ORDER,
    modelled: WORKBOOK_MODELLED,
  });
  const blockVerdicts: Array<{ path: string; key: string; verdict: Verdict }> = [];
  const rowVerdicts: Array<{ path: string; what: string; wanted: Map<number, string> }> = [];
  // a row's or column's style as the format it is in its own file (cell-format.ts: the default's is none)
  const formats = {
    base: cellFormatsOf(base),
    main: cellFormatsOf(main),
    draft: cellFormatsOf(draft),
  };
  const styleIn = {
    base: formatIn(formats.base),
    main: formatIn(formats.main),
    draft: formatIn(formats.draft),
  };
  // the draft's styles brought into the merged file's, made once its styles part is final
  let importer: StyleImporter | null | undefined;
  const draftStyle = async (index: string): Promise<string | undefined> => {
    if (importer === undefined) {
      const target = (await zip.file(STYLES_PART)?.async('string'))?.replace(/^\uFEFF/, '');
      const source = textOf(draft, STYLES_PART);
      importer =
        target !== undefined && source !== undefined
          ? new StyleImporter(target, source, limits.depth)
          : null;
    }
    return index === '0' ? '0' : importer?.importXf(index);
  };
  // named cell styles both sides added (Main "Input", the draft "Calculation"): one list holding
  // both, by name, not one side's list (the sixteenth review, should 1). Any other change to them
  // on both sides is still the draft's change lost.
  const namedAdded = ((): string[] | null => {
    const [b, m, d] = [
      textOf(base, STYLES_PART),
      textOf(main, STYLES_PART),
      textOf(draft, STYLES_PART),
    ];
    if (b === undefined || m === undefined || d === undefined) return null;
    const [byMain, byDraft] = [
      namedStylesChange(b, m, limits.depth),
      namedStylesChange(b, d, limits.depth),
    ];
    return byMain.change === 'added' && byDraft.change === 'added' ? byDraft.added : null;
  })();
  for (const pair of pairs) {
    const [basePath, mainPath, draftPath, resultPath] = pair.paths;
    // each side's part as it reads in the merged file's positions
    const read = (pkg: Package, path: string, sideMoves: Moves, name: string | undefined) => {
      const text = textOf(pkg, path);
      if (text === undefined) return null;
      const moved =
        name === undefined ? { xml: text, exact: () => true } : sideMoves.sheet(text, name);
      const blocks = blocksByKey(moved.xml, pair.modelled);
      const every = blocksByKey(moved.xml, new Set(), true);
      return (
        blocks && every && { blocks, every, exact: moved.exact, links: linksOf(pkg, path), text }
      );
    };
    const [b, m, d] = [
      read(base, basePath, moves.base, pair.names?.[0]),
      read(main, mainPath, moves.main, pair.names?.[1]),
      read(draft, draftPath, moves.branch, pair.names?.[2]),
    ];
    if (!b || !m || !d) continue;
    const resultRead = (await zip.file(resultPath)?.async('string'))?.replace(/^﻿/, '');
    if (resultRead === undefined) continue;
    let resultXml: string = resultRead;
    const draftXml = textOf(draft, draftPath) ?? '';
    const keys = new Set([...b.blocks.keys(), ...m.blocks.keys(), ...d.blocks.keys()]);
    const resultRelsPath = relsPathFor(resultPath);
    const addedLinks: string[] = [];
    for (const key of keys) {
      const [cb, cm, cd] = [
        canonicalBlock(b.blocks.get(key), b.links),
        canonicalBlock(m.blocks.get(key), m.links),
        canonicalBlock(d.blocks.get(key), d.links),
      ];
      const what = `the ${blockName(key)} ${pair.what}`;
      // brought in by name below, as the cells' styles are
      if (
        namedAdded &&
        basePath === STYLES_PART &&
        (key === 'cellStyles' || key === 'cellStyleXfs')
      )
        continue;
      if (cd === cb || cd === cm) {
        // Main's as the writer moved it: when the engine cannot move it exactly, it is not compared
        if (m.exact(key))
          blockVerdicts.push({
            path: resultPath,
            key,
            verdict: { what, want: 'main', canonicalWanted: cm },
          });
        continue;
      }
      if (cm !== cb) {
        unmerged.push(`The draft’s change to ${what}, which Main also changed: Main’s is kept.`);
        continue;
      }
      // the date system: the merged file's dates are written as Main's serial numbers, so the
      // draft's switch would move every date in it by four years
      if (
        key === 'workbookPr' &&
        counts1904(d.blocks.get(key)?.text) !== counts1904(m.blocks.get(key)?.text)
      ) {
        unmerged.push(
          `The draft’s change to the workbook’s date system (dates counted from 1900 or 1904) is not in the merged file: every date in it would move by four years. Main’s is kept.`,
        );
        continue;
      }
      let block = d.blocks.get(key);
      const linked = (block?.text ?? m.blocks.get(key)?.text ?? '').match(/\b\w+:id="/);
      // links to web addresses get relationships of their own; others must be Main's
      const relinkedText =
        block && linked && relsKey(main, mainPath) !== relsKey(draft, draftPath)
          ? relinked(
              block.text,
              textOf(draft, relsPathFor(draftPath)) ?? '',
              (await zip.file(resultRelsPath)?.async('string')) ?? '',
              addedLinks,
            )
          : undefined;
      if (block && relinkedText) block = { ...block, text: relinkedText };
      const why = rebuilt
        ? 'the file was rebuilt'
        : !d.exact(key)
          ? 'rows or columns it is about moved, and the engine cannot move it with them'
          : linked && relinkedText === null && relsKey(main, mainPath) !== relsKey(draft, draftPath)
            ? 'what it links to differs between the two'
            : null;
      if (why) {
        unmerged.push(
          `The draft’s change to ${what} is not in the merged file (${why}): Main’s is kept.`,
        );
        continue;
      }
      const spliced = splice(resultXml, key, block, pair.order, pair.modelled, draftXml);
      if (spliced === null) {
        unmerged.push(
          `The draft’s change to ${what} is not in the merged file (it could not be placed): Main’s is kept.`,
        );
        continue;
      }
      if (key === 'calcPr' && valueSettings(block?.text) !== valueSettings(m.blocks.get(key)?.text))
        calculationChanged = true;
      resultXml = key === 'calcPr' ? keepRecalculation(spliced, resultXml) : spliced;
      carried.push(what);
      blockVerdicts.push({
        path: resultPath,
        key,
        verdict: { what, want: 'draft', canonicalWanted: cd },
      });
    }
    // a block the writer writes from the model, which only the draft changed in a way the model
    // does not see (a rule's priority, a data bar's colours, a font's character set) and which
    // the writer left as Main has it: the draft's, as the model's own merge would have been
    const resultEvery = blocksByKey(resultXml, new Set(), true);
    const resultLinks = linksOf(result, resultPath);
    const everyKey = new Set([...b.every.keys(), ...m.every.keys(), ...d.every.keys()]);
    // style lists are numbered, and each refers to the others by number: one is the draft's only
    // when it is all the draft changed, and Main and the merged file have base's styles
    const sameAll = (
      x: Map<string, Block>,
      y: Map<string, Block>,
      xLinks = b.links,
      yLinks = b.links,
    ) =>
      [...everyKey].every(
        (k) => canonicalBlock(x.get(k), xLinks) === canonicalBlock(y.get(k), yLinks),
      );
    const isStyles = pair.paths[0] === STYLES_PART;
    // the writer imported the draft's styles its cells use (it changed the styles), or Main did:
    // what the draft's lists hold beyond that is the model's to judge
    const stylesAsBase =
      isStyles &&
      sameAll(b.every, m.every, b.links, m.links) &&
      !!resultEvery &&
      sameAll(m.every, resultEvery, m.links, resultLinks);
    // every style list the draft changed keeps its numbering: each can be the draft's alone
    const stylesAlone =
      stylesAsBase &&
      [...everyKey]
        .filter(
          (k) =>
            canonicalBlock(b.every.get(k), b.links) !== canonicalBlock(d.every.get(k), d.links),
        )
        .every(
          (k) =>
            !STYLE_ITEM[k] ||
            styleItems(b.every.get(k)?.text, k).length ===
              styleItems(d.every.get(k)?.text, k).length,
        );
    for (const key of everyKey) {
      // a conflict's decision is the model's: not filled in from the draft's file
      if (!resultEvery || input.plan.conflicted) continue;
      if (!FAST_FORWARD.test(key) && key !== 'tableParts') continue;
      const [cb, cm, cd, cr] = [
        canonicalBlock(b.every.get(key), b.links),
        canonicalBlock(m.every.get(key), m.links),
        canonicalBlock(d.every.get(key), d.links),
        canonicalBlock(resultEvery.get(key), resultLinks),
      ];
      if (cd === cb || cd === cm || cm !== cb || cr !== cm) continue;
      // which tables a sheet has: the table parts are merged on their own, and a table the draft
      // added or removed is named there; one only unlinked or linked twice is named here
      if (key === 'tableParts') {
        unmerged.push(
          `The draft’s change to which tables are on ${pair.what.replace(/^on /, '')} is not in the merged file: Main’s is kept.`,
        );
        continue;
      }
      if (STYLE_ITEM[key]) {
        const [was, now] = [
          styleItems(b.every.get(key)?.text, key),
          styleItems(d.every.get(key)?.text, key),
        ];
        const renumbered = !stylesAsBase || now.length !== was.length;
        // styles the draft appended keep every other style's number: the writer imports those
        // its cells use, which is the model's merge, and the rest change nothing anyone sees
        if (now.length > was.length && was.every((item, i) => item === now[i])) continue;
        // a cell's font, fill, border or number format is carried by value (the writer imports
        // it), so a list the draft's application wrote in another order loses nothing; a
        // differential format is named by its number from conditional formats and table styles,
        // which the model does not carry: one removed or put in between gives every later one
        // another number, so the draft's change cannot be carried
        // a cell's, row's or column's font, fill, border and number format are carried by value
        // (the writers and the rows and columns below bring in what they use): what the draft's
        // list holds that the merged file's does not, no cell carried (a font no cell uses, say)
        if (renumbered && key !== 'dxfs') {
          const kept = new Set(styleItems(resultEvery.get(key)?.text, key).map(canonicalXml));
          const before = new Set(was.map(canonicalXml));
          const lost = now.map(canonicalXml).filter((item) => !before.has(item) && !kept.has(item));
          if (lost.length)
            unmerged.push(
              `The draft’s change to ${lost.length === 1 ? 'one of' : `${lost.length} of`} the ${blockName(key)} ${pair.what} is not in the merged file (no cell uses ${lost.length === 1 ? 'it' : 'them'}, and the lists are numbered differently in the versions): Main’s is kept.`,
            );
          continue;
        }
        if (renumbered) {
          unmerged.push(
            `The draft’s change to the ${blockName(key)} ${pair.what} is not in the merged file (it added or removed some in between, so the others’ numbers differ): Main’s is kept.`,
          );
          continue;
        }
      }
      const what = `the ${blockName(key)} ${pair.what}`;
      const why = rebuilt
        ? 'the file was rebuilt'
        : !d.exact(key)
          ? 'rows or columns it is about moved, and the engine cannot move it with them'
          : STYLE_ITEM[key] && !stylesAlone
            ? 'the draft changed other styles too, so their numbers may differ'
            : null;
      const spliced = why
        ? null
        : splice(resultXml, key, d.every.get(key), pair.order, new Set(), draftXml, true);
      if (spliced === null) {
        unmerged.push(
          `The draft’s change to ${what} is not in the merged file (${why ?? 'it could not be placed'}): Main’s is kept.`,
        );
        continue;
      }
      resultXml = spliced;
      carried.push(what);
    }
    // each row's settings, for a sheet
    if (pair.names) {
      const rowsOf = (sideMoves: Moves, name: string, pkg: Package, path: string) =>
        movedRowSettings(
          textOf(pkg, path) ?? '',
          sideMoves.transforms.get(name.toLowerCase())?.rows,
        );
      const [rb, rm, rd] = [
        rowsOf(moves.base, pair.names[0], base, basePath),
        rowsOf(moves.main, pair.names[1], main, mainPath),
        rowsOf(moves.branch, pair.names[2], draft, draftPath),
      ];
      const wanted = new Map<number, string>();
      const sheetWhat = pair.what;
      for (const r of new Set([...rb.keys(), ...rm.keys(), ...rd.keys()])) {
        const [sb, sm, sd] = [rb.get(r) ?? '', rm.get(r) ?? '', rd.get(r) ?? ''];
        const what = `the height, hiding, grouping or style of row ${r} ${sheetWhat}`;
        // compared with each style as the format it is: files number their styles differently
        const [kb, km, kd] = [
          rowKey(sb, styleIn.base),
          rowKey(sm, styleIn.main),
          rowKey(sd, styleIn.draft),
        ];
        if (kd === kb || kd === km) {
          if (sm || rowSettings(resultXml).has(r)) wanted.set(r, sm);
          continue;
        }
        if (km !== kb) {
          unmerged.push(`The draft’s change to ${what}, which Main also changed: Main’s is kept.`);
          if (sm) wanted.set(r, sm);
          continue;
        }
        // the draft's style as the merged file numbers it, the rebuild's styles part as much as
        // Main's: it is final by now (eleventh review, must 5)
        const style = styleOf(sd);
        const brought = style ? await draftStyle(style) : style;
        const own = brought === undefined ? undefined : sd.replace(/(^| )s=\d+/, `$1s=${brought}`);
        const placed = own === undefined ? null : withRowSettings(resultXml, r, own);
        if (placed === null || own === undefined) {
          unmerged.push(
            `The draft’s change to ${what} is not in the merged file (${brought === undefined ? 'its style could not be brought in' : 'it could not be placed'}): Main’s is kept.`,
          );
          continue;
        }
        resultXml = placed;
        carried.push(what);
        wanted.set(r, own);
      }
      if (!rebuilt) rowVerdicts.push({ path: resultPath, what: sheetWhat, wanted });
      // each column's settings, three ways, each style as the format it is
      const colsOf = (sideMoves: Moves, name: string, pkg: Package, path: string) =>
        movedColumnAttributes(
          textOf(pkg, path) ?? '',
          sideMoves.transforms.get(name.toLowerCase())?.cols,
        );
      const [colsB, colsM, colsD] = [
        colsOf(moves.base, pair.names[0], base, basePath),
        colsOf(moves.main, pair.names[1], main, mainPath),
        colsOf(moves.branch, pair.names[2], draft, draftPath),
      ];
      const columns = movedColumnAttributes(resultXml, undefined);
      const columnsBoth: number[] = [];
      const columnsLost: number[] = [];
      const columnsCarried: number[] = [];
      for (const c of new Set([...colsB.keys(), ...colsM.keys(), ...colsD.keys()])) {
        const [kb, km, kd] = [
          columnSettings(colsB.get(c), styleIn.base),
          columnSettings(colsM.get(c), styleIn.main),
          columnSettings(colsD.get(c), styleIn.draft),
        ];
        if (kd === kb || kd === km) continue;
        if (km !== kb) {
          columnsBoth.push(c);
          continue;
        }
        const own = { ...colsD.get(c) };
        const brought = own.style === undefined ? own.style : await draftStyle(own.style);
        if (own.style !== undefined && brought === undefined) {
          columnsLost.push(c);
          continue;
        }
        if (brought !== undefined) own.style = brought;
        if (Object.keys(own).length) columns.set(c, own);
        else columns.delete(c);
        columnsCarried.push(c);
      }
      const columnsWhat = (list: number[]): string =>
        `the style, width, hiding or grouping of column${list.length > 1 ? 's' : ''} ${columnList(list)} ${sheetWhat}`;
      if (columnsCarried.length) {
        const placed = withColumnAttributes(resultXml, columns);
        if (placed === null) columnsLost.push(...columnsCarried);
        else {
          resultXml = placed;
          carried.push(columnsWhat(columnsCarried));
        }
      }
      if (columnsBoth.length)
        unmerged.push(
          `The draft’s change to ${columnsWhat(columnsBoth)}, which Main also changed: Main’s is kept.`,
        );
      if (columnsLost.length)
        unmerged.push(
          `The draft’s change to ${columnsWhat(columnsLost)} is not in the merged file (its style could not be brought in): Main’s is kept.`,
        );
    }
    if (addedLinks.length) {
      const rels =
        (await zip.file(resultRelsPath)?.async('string')) ??
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
      // the hyperlinks the draft’s block replaced, which nothing uses now, go
      const used = (id: string): boolean => resultXml.includes(`"${id}"`);
      zip.file(
        resultRelsPath,
        rels
          .replace(/<(?:\w+:)?Relationship\b[^>]*\/>/g, (tag) => {
            const rel = attributesOf(tag);
            return !isInternalTarget(rel.TargetMode) &&
              (rel.Type ?? '').endsWith('/hyperlink') &&
              !used(rel.Id ?? '')
              ? ''
              : tag;
          })
          .replace(/<\/(\w+:)?Relationships>\s*$/, (end) => `${addedLinks.join('')}${end}`),
      );
      touchedParts.push(resultRelsPath);
      changed = true;
    }
    if (resultXml !== (await zip.file(resultPath)?.async('string'))?.replace(/^﻿/, '')) {
      zip.file(resultPath, resultXml);
      touchedParts.push(resultPath);
      changed = true;
    }
  }

  // the named cell styles the draft added, beside Main's
  if (namedAdded?.length && !rebuilt) {
    await draftStyle('0');
    for (const xfId of namedAdded) importer?.importNamed(xfId);
  }
  // the draft's styles the rows and columns brought in
  if (importer?.changed) {
    zip.file(STYLES_PART, importer.xml());
    touchedParts.push(STYLES_PART);
    changed = true;
  }
  const buffer = changed ? await result.write(zip) : input.written;

  // the written file against what the rule expects: a difference nobody decided is named
  if (!rebuilt) {
    const written = changed ? readWorkbook(buffer, limits) : result;
    const differs = (verdict: Verdict): string =>
      `The merged file’s ${verdict.what.replace(/^the /, '')} is not ${verdict.want === 'main' ? 'Main’s' : 'the draft’s'}, as the merge decided.`;
    for (const [name, verdict] of verdicts) {
      const bytes = written.content(name);
      const own =
        bytes === undefined
          ? undefined
          : /\.(xml|vml)$/i.test(name)
            ? stampless(name, UTF8.decode(bytes).replace(/^﻿/, ''))
            : hashOf(bytes);
      const outside = relsKey(written, name, 'external');
      const now = own !== undefined && outside ? `${own}\n${outside}` : own;
      if (now !== verdict.canonicalWanted) unmerged.push(differs(verdict));
    }
    for (const { path, key, verdict } of blockVerdicts) {
      const text = textOf(written, path);
      const blocks = text === undefined ? null : blocksByKey(text, new Set());
      if (!blocks) continue;
      if (canonicalBlock(blocks.get(key), linksOf(written, path)) !== verdict.canonicalWanted)
        unmerged.push(differs(verdict));
    }
    for (const { path, what, wanted } of rowVerdicts) {
      const now = rowSettings(textOf(written, path) ?? '');
      for (const r of new Set([...now.keys(), ...wanted.keys()]))
        if ((now.get(r) ?? '') !== (wanted.get(r) ?? ''))
          unmerged.push(
            `The merged file’s height, hiding or grouping of row ${r} ${what} is not as the merge decided.`,
          );
    }
  }
  return {
    buffer,
    unmerged,
    carried,
    touchedParts,
    ...(calculationChanged ? { calculationChanged: true as const } : {}),
  };
}

/** The workbook part with the draft's calculation settings, the writer's request to recalculate on opening kept. */
function keepRecalculation(spliced: string, before: string): string {
  const had = /<(?:\w+:)?calcPr\b[^>]*\bfullCalcOnLoad="(1|true)"/.test(before);
  if (!had) return spliced;
  return spliced.replace(
    /<((?:\w+:)?calcPr)\b([^>]*?)(\/?)>/,
    (whole, name: string, attrs: string, slash: string) =>
      /\bfullCalcOnLoad=/.test(attrs) ? whole : `<${name}${attrs} fullCalcOnLoad="1"${slash}>`,
  );
}

function blockName(key: string): string {
  if (key.startsWith('ext:')) {
    const uri = key.slice(4).replace(/#\d+$/, '');
    return EXTENSION_NAMES[uri] ?? `extension ${uri}`;
  }
  const local = key.replace(/#\d+$/, '');
  return BLOCK_NAMES[local] ?? `<${local}> settings`;
}

/** Prefixes a block uses, beyond those it declares itself. */
function prefixesUsed(text: string): Set<string> {
  const used = new Set<string>();
  for (const match of text.matchAll(/<\/?([A-Za-z_][\w.-]*):|\s([A-Za-z_][\w.-]*):[\w.-]+\s*=/g)) {
    const prefix = match[1] ?? match[2];
    if (prefix !== 'xmlns' && prefix !== 'xml') used.add(prefix);
  }
  for (const match of text.matchAll(/\sxmlns:([\w.-]+)=/g)) used.delete(match[1]);
  return used;
}

/**
 * The part with the draft's block put in place of the result's (`block`
 * undefined: the draft removed it). The namespaces the block uses are
 * declared on the result's root as the draft declares them.
 */
function splice(
  xml: string,
  key: string,
  block: Block | undefined,
  order: string[],
  modelled: Set<string>,
  draftXml: string,
  all = false,
): string | null {
  const top = topLevel(xml);
  const draftTop = topLevel(draftXml);
  if (!top || !draftTop) return null;
  let text = block?.text ?? '';
  let out = xml;
  // the namespaces it needs
  const rootAttributes = attributesOf(top.rootOpen);
  const draftRoot = attributesOf(draftTop.rootOpen);
  let rootOpen = top.rootOpen;
  for (const prefix of prefixesUsed(text)) {
    if (rootAttributes[`xmlns:${prefix}`] !== undefined) continue;
    const uri = draftRoot[`xmlns:${prefix}`];
    if (uri === undefined) return null;
    rootOpen = rootOpen.replace(/\s*(\/?)>$/, ` xmlns:${prefix}="${uri}"$1>`);
    const ignorable = (draftRoot['mc:Ignorable'] ?? '').split(/\s+/);
    if (ignorable.includes(prefix)) {
      if (rootAttributes['mc:Ignorable'] !== undefined)
        rootOpen = rootOpen.replace(
          /mc:Ignorable="([^"]*)"/,
          (_, list: string) => `mc:Ignorable="${list} ${prefix}"`,
        );
      else {
        if (rootAttributes['xmlns:mc'] === undefined && !rootOpen.includes('xmlns:mc='))
          rootOpen = rootOpen.replace(
            /\s*(\/?)>$/,
            ` xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"$1>`,
          );
        rootOpen = rootOpen.replace(/\s*(\/?)>$/, ` mc:Ignorable="${prefix}"$1>`);
      }
    }
  }
  const blocks = blocksByKey(xml, modelled, all) ?? new Map<string, Block>();
  const existing = blocks.get(key);
  if (key.startsWith('ext:')) {
    const list = top.blocks.find((candidate) => candidate.local === 'extLst');
    if (existing) out = out.slice(0, existing.start) + text + out.slice(existing.end);
    else if (!text) return out;
    else if (list) {
      const closeAt = list.end - (/<\/[\w:]*extLst>$/.exec(list.text)?.[0].length ?? 0);
      out = out.slice(0, closeAt) + text + out.slice(closeAt);
    } else {
      const prefix = /^<(\w+:)?/.exec(top.rootOpen)?.[1] ?? '';
      text = `<${prefix}extLst>${text}</${prefix}extLst>`;
      out = out.slice(0, top.close) + text + out.slice(top.close);
    }
  } else if (existing) out = out.slice(0, existing.start) + text + out.slice(existing.end);
  else if (text) {
    const local = key.replace(/#\d+$/, '');
    const at = order.indexOf(local);
    if (at < 0) return null;
    const next = top.blocks.find((candidate) => order.indexOf(candidate.local) > at);
    const where = next ? next.start : top.close;
    out = out.slice(0, where) + text + out.slice(where);
  }
  if (rootOpen !== top.rootOpen) {
    const start = out.indexOf(top.rootOpen);
    out = out.slice(0, start) + rootOpen + out.slice(start + top.rootOpen.length);
  }
  return out;
}

type Side = 'base' | 'main' | 'branch';

/** Blocks that hold no cell position: the same wherever rows move. */
const POSITIONLESS = new Set([
  'sheetPr',
  'sheetViews',
  'sheetFormatPr',
  'sheetCalcPr',
  'sheetProtection',
  'phoneticPr',
  'printOptions',
  'pageMargins',
  'pageSetup',
  'headerFooter',
  'customProperties',
  'picture',
  'legacyDrawingHF',
  'drawingHF',
]);

/** Blocks whose positions the shift moves (shift-refs.ts), and extensions it moves. */
const SHIFTED = new Set([
  'hyperlinks',
  'autoFilter',
  'sortState',
  'scenarios',
  'dataConsolidate',
  'protectedRanges',
  'ignoredErrors',
  'cellWatches',
  'rowBreaks',
  'colBreaks',
  'oleObjects',
  'controls',
  'ext:{05C60535-1F16-4fd2-B633-F4F36F0B64E0}',
]);

/**
 * Blocks the shift moves exactly on a sheet whose columns moved too: a page
 * break follows its own row or column (shift-refs.ts sheetRangeSplices).
 */
const SHIFTED_WITH_COLUMNS = new Set(['rowBreaks', 'colBreaks']);

/** What a part or block reads as once moved into the merged file's positions, and whether that is exact. */
export interface Moved {
  text: string;
  exact: boolean;
}

/** How one side's rows and columns sit in the merged file, sheet by sheet (by that side's sheet names). */
export class Moves {
  readonly transforms = new Map<string, SheetTransform>();
  private readonly colsMoved = new Set<string>();
  /** by the side's sheet names (lower-cased): the table columns the other sides inserted */
  private readonly inserted = new Map<string, ColumnSource>();
  readonly shift: ShiftRefs;

  /**
   * One version's sheets as another's layout has them, by the first's sheet
   * names (lower-cased): what a comparison moves the earlier version through
   * (also-different.ts). Only those moved or renamed are kept.
   */
  static of(transforms: Map<string, SheetTransform>, maxDepth: number): Moves {
    const moves = new Moves(null, 'main', maxDepth);
    for (const [name, transform] of transforms) {
      // a sheet removed: its parts are compared as removed, not moved
      if (!transform.newName) continue;
      const rowsKept = transform.rows.isIdentity();
      const colsKept = transform.cols.isIdentity();
      if (rowsKept && colsKept && transform.newName?.toLowerCase() === name) continue;
      moves.transforms.set(name, transform);
      if (!colsKept) moves.colsMoved.add(name);
    }
    return moves;
  }

  constructor(
    plan: MergePlan | null,
    side: Side,
    private readonly maxDepth: number,
    tables?: Map<PlanSheet, Partial<Record<SourceSide, TableDefinition[]>>>,
  ) {
    for (const sheet of plan?.sheets ?? []) {
      const name =
        side === 'base' ? sheet.baseName : side === 'main' ? sheet.mainName : sheet.branchName;
      if (!name) continue;
      // the version's own length too: its lines past the last the result keeps are gone, not
      // shifted (a record the other side deleted, moved to the end on this side: must 1)
      const last = (origins: MergePlan['sheets'][number]['rows']): number =>
        origins.reduce((most, origin) => Math.max(most, origin[side] ?? 0), 0);
      const rowsLength = Math.max(last(sheet.rows), sheet.lengths?.rows[side] ?? 0);
      const colsLength = Math.max(last(sheet.cols), sheet.lengths?.cols[side] ?? 0);
      const rowsKept = keepsPositions(sheet.rows, side) && rowsLength === last(sheet.rows);
      const colsKept = keepsPositions(sheet.cols, side) && colsLength === last(sheet.cols);
      if (rowsKept && colsKept && name === sheet.name) continue;
      this.transforms.set(name.toLowerCase(), {
        newName: sheet.name,
        rows: axisMapFromOrigins(sheet.rows, side, rowsLength),
        cols: axisMapFromOrigins(sheet.cols, side, colsLength),
      });
      if (!colsKept) this.colsMoved.add(name.toLowerCase());
      const sides = tables?.get(sheet);
      if (!colsKept && sides)
        this.inserted.set(name.toLowerCase(), columnSource(sheet, sides, side));
    }
    // ranges cover the records they covered, as the merge read them (range-records.ts, must 3)
    this.shift = (text, own) =>
      recordsFormula(text, own, (name) => this.transforms.get(name.toLowerCase()));
  }

  get none(): boolean {
    return !this.transforms.size;
  }

  /** A part moved: tables, pivot tables and drawings with their sheet's rows, charts and pivot caches with every sheet's. */
  part(name: string, text: string, pkg: Package, sheets: Map<string, string>): Moved {
    return this.partOf(name, text, () => [...owners(pkg, name, sheets)][0]);
  }

  /** A part moved, given the sheet whose relationships reach it (the first, when several do). */
  partOf(name: string, text: string, own: () => string | undefined): Moved {
    if (this.none) return { text, exact: true };
    const settled = (out: { xml: string } | { refusal: string } | string | null): Moved =>
      out === null || (typeof out !== 'string' && 'refusal' in out)
        ? { text, exact: false }
        : { text: typeof out === 'string' ? out : out.xml, exact: true };
    if (/^xl\/(tables|pivotTables|drawings)\/[^/]+\.xml$/i.test(name)) {
      const sheet = own();
      const transform = sheet && this.transforms.get(sheet.toLowerCase());
      // a table on a sheet that did not move: its formulas may read one that did
      if (sheet && !transform && /^xl\/tables\//i.test(name)) {
        const moved = shiftTableFormulas(text, sheet, this.shift, this.maxDepth);
        return moved === null ? { text, exact: false } : { text: moved, exact: true };
      }
      if (!sheet || !transform) return { text, exact: true };
      // its columns move with the sheet's, and a table gains the columns the other side inserted
      if (/^xl\/tables\//i.test(name))
        return settled(
          shiftTable(
            text,
            sheet,
            transform.rows,
            this.shift,
            this.maxDepth,
            transform.cols,
            this.inserted.get(sheet.toLowerCase()),
          ),
        );
      if (/^xl\/pivotTables\//i.test(name))
        return settled(
          shiftPivotTable(text, sheet, transform.rows, this.shift, this.maxDepth, transform.cols),
        );
      return settled(shiftDrawingAnchors(text, transform.rows, this.maxDepth, transform.cols));
    }
    if (/^xl\/charts\/chart(Ex)?\d*\.xml$/i.test(name))
      return settled(shiftChartFormulas(text, this.shift, this.maxDepth));
    if (/^xl\/ctrlProps\/[^/]+\.xml$/i.test(name)) {
      const sheet = own();
      return sheet
        ? { text: shiftControlFormulas(text, sheet, this.shift), exact: true }
        : { text, exact: false };
    }
    if (/^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/i.test(name)) {
      let out = text;
      for (const transform of this.transforms.values()) {
        const shifted = shiftPivotCache(
          out,
          must(transform.newName, 'a sheet the merge keeps'),
          this.shift,
          this.maxDepth,
        );
        if ('refusal' in shifted) return { text, exact: false };
        out = shifted.xml;
      }
      return { text: out, exact: true };
    }
    // threaded comments: each to its cell's new row, as the writer moves them (the nineteenth
    // review, should 2); one on a row deleted goes, as its cell does
    if (/^xl\/threadedComments\/[^/]+\.xml$/i.test(name)) {
      const sheet = own();
      return sheet
        ? { text: shiftComments(text, sheet, this.shift, this.maxDepth), exact: true }
        : { text, exact: false };
    }
    // a part the engine does not know the positions of
    return { text, exact: false };
  }

  /** A sheet part with the blocks the shift knows moved, and which blocks are exact once moved. */
  sheet(xml: string, name: string): { xml: string; exact: (key: string) => boolean } {
    const whole = { xml, exact: () => true };
    if (this.none) return whole;
    const transform = this.transforms.get(name.toLowerCase());
    // another sheet's rows moved: what refers to it moves; positions of this sheet stay.
    // Nothing here reads a cell: the rows and cells are left out of the index
    const worksheet = new WorksheetText(xml, this.maxDepth, false);
    const splices = sheetRangeSplices(worksheet, name, this.shift);
    const extended = extensionSplices(xml, name, this.shift, this.maxDepth);
    const ok = splices !== null && extended !== null;
    const moved = ok
      ? worksheet.part.spliced([
          ...splices,
          ...extended,
          ...(transform ? objectAnchorSplices(xml, transform.rows, this.maxDepth) : []),
        ])
      : xml;
    return {
      xml: moved,
      exact: (key) => {
        const local = key.replace(/#\d+$/, '');
        if (POSITIONLESS.has(local)) return true;
        if (!transform) return ok;
        if (this.colsMoved.has(name.toLowerCase())) return ok && SHIFTED_WITH_COLUMNS.has(local);
        return ok && SHIFTED.has(key.startsWith('ext:') ? key : local);
      },
    };
  }
}
