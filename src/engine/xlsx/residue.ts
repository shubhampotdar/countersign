/**
 * What a workbook's package holds that its model does not (the tenth
 * review, must 4): read once with the model, compared by the diff after the
 * models, so a comparison says "No changes" only of two files alike in all
 * but the noise every save makes. Completeness by construction: every part
 * and every block of every part is compared, in a canonical form, less what
 * the model accounts for and less a short named list of noise
 * (docs/limitations.md):
 *
 *  - the calculation chain, the request to recalculate on opening and the
 *    version that last calculated; the time, author and revision of the
 *    last save; the application's statistics and version; revision ids;
 *    Countersign's own stamp; the thumbnail picture;
 *  - where the window and the cursor were at the save: the window's size
 *    and place, the selected sheet, the selected cells and the scroll
 *    position (unmodelled.ts `withoutViewState`, WORKBOOK_MODELLED).
 *
 * The earlier version's blocks, parts, rows and cells are moved into the
 * later one's layout first (unmodelled.ts `Moves`), so what only moved with
 * inserted rows or columns is no difference. Each difference left is named
 * by a phrase (BLOCK_NAMES, the part's kind, a row's or a cell's settings),
 * or by the place it is in.
 */
import { createHash } from 'node:crypto';
import type { Package } from '../common/archive';
import { canonicalXml } from '../common/canonical-xml';
import type { Limits } from '../common/limits';
import { withoutSavedNoise } from '../common/saved-noise';
import { attributesOf } from '../common/xml';
import { colToLetters } from './a1';
import type { SheetTransform } from './formula';
import { workbookParts } from './items-read';
import { partKindName } from './parts';
import { ROW_SETTINGS, rowSettings } from './row-attributes';
import { cellKey, type CellModel, type SheetModel, type WorkbookModel } from './types';
import {
  BLOCK_NAMES,
  blocksByKey,
  canonicalBlock,
  COMMENTS_PART,
  EXTENSION_NAMES,
  linksOf,
  Moves,
  noteShapes,
  owners,
  partName,
  relsKey,
  STYLES_MODELLED,
  STYLES_PART,
  textOf,
  WORKBOOK_MODELLED,
} from './unmodelled';

/** What a sheet's part holds beyond its model. */
export interface SheetResidue {
  /** the part's root and the blocks the model does not hold, relationship ids as what they point at; column widths left out */
  shell: string;
  /** each row's settings (rowSettings), its style as the style it is */
  rows: Record<number, string>;
  /** by `r:c`: what a cell holds beyond its model (`cellExtras`) */
  cells: Record<string, string>;
  /** the columns' settings but their widths (the model's), as runs: first, last, settings */
  cols: Array<[number, number, string]>;
}

/** What a workbook's package holds beyond its model, read with it (parse.ts). */
export interface WorkbookResidue {
  /** each part not modelled, in a canonical form (positioned parts) or as a hash */
  parts: Record<string, string>;
  /** each part's name as a person calls it, and the sheet it is on */
  partNames: Record<string, { what: string; sheet?: string }>;
  /** each comments part's notes' formatting and authors (their text is modelled) */
  notes: Record<string, string[]>;
  sheets: Record<string, SheetResidue>;
  /** the styles' and the workbook part's blocks the model does not hold, canonical */
  styles: Record<string, string>;
  /** each cell format (cellXfs) as all it says, by number: what a cell's `f=` points at */
  cellStyles: string[];
  workbook: Record<string, string>;
}

const hash = (bytes: Uint8Array | string): string =>
  `#${createHash('sha256').update(bytes).digest('hex').slice(0, 32)}`;

/** Parts whose positions move with a sheet's rows, or whose formulas read cells: kept as text to be moved. */
const POSITIONED =
  /^xl\/(tables|pivotTables|drawings|charts|ctrlProps|pivotCache)\/[^/]+\.xml$|^xl\/drawings\/[^/]+\.vml$/i;

/**
 * Parts compared otherwise: the package's own lists (content types and
 * relationships, which say where parts are), the styles (by each cell's
 * format, and their blocks), the shared strings (by each cell's text, and
 * its formatted runs), and the calculation chain (noise).
 */
const ACCOUNTED_PART =
  /^(\[Content_Types\]\.xml|.*\.rels|xl\/styles\.xml|xl\/sharedStrings\.xml|xl\/calcChain\.xml)$/i;

/** A sheet's blocks the model holds: its cells, conditional formats and validations (items), and the used range it caches. */
const SHEET_IN_MODEL = new Set([
  'dimension',
  'sheetData',
  'conditionalFormatting',
  'dataValidations',
]);

/** The key of where a part points outside the file, after its name. */
const OUTSIDE = ' →';

/** A part's text as compared: a hash as it is, a positioned part's text canonical. */
const compared = (text: string | undefined): string | undefined =>
  text === undefined || text.startsWith('#') ? text : canonicalXml(text);

/** A part's text with every place in it left out: cell references, and a drawing's anchor cells. */
const withoutPlaces = (text: string | undefined): string | undefined =>
  compared(text)
    ?.replace(/\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?/g, '·')
    .replace(/<(\w+:)?(col|row|colOff|rowOff|Row|Column)>\d+</g, '<$1$2>·<')
    .replace(/<(\w+:)?Anchor>[^<]*</g, '<$1Anchor>·<');

/** What the noise list leaves out of a part beyond the saved noise: the thumbnail, Countersign's stamp. */
const NOISE_PART = /^docProps\/thumbnail\.\w+$/i;

/**
 * A part without the noise a comparison leaves out beyond a save's
 * (common/saved-noise.ts): Countersign's stamp in the custom properties, and
 * the time the file was first saved, which a program writing a new file
 * sets to the moment it writes.
 */
export function withoutStamp(part: string, xml: string): string {
  if (/^docProps\/core\.xml$/i.test(part))
    return xml.replace(/<(dcterms:created)\b[^>]*>[\s\S]*?<\/\1>/g, '');
  if (!/^docProps\/custom\.xml$/i.test(part)) return xml;
  return xml
    .replace(
      /<(?:\w+:)?property\b[^>]*\bname="Countersign[^"]*"[^>]*>[\s\S]*?<\/(?:\w+:)?property>/g,
      '',
    )
    .replace(/\spid="[^"]*"/g, '');
}

/** Whether a part is a custom properties part left with no property once the stamp is taken out. */
export function isOnlyStamp(part: string, xml: string): boolean {
  return /^docProps\/custom\.xml$/i.test(part) && !/<(?:\w+:)?property\b/.test(xml);
}

/** The styles part's lists by number, for a style index read whole. */
interface Styles {
  /** each cell format (cellXfs) as all it says: font, fill, border, number format, alignment, protection, named style */
  whole: string[];
  /** each cell format as what the model does not hold of it: protection, a leading apostrophe, the named style */
  beyond: string[];
  /** the differential formats (conditional formats, tables, table styles), canonical, by number */
  dxfs: string[];
}

/** A text with each differential format it names by number (`…dxfId`) named by what that format says. */
function withDxfs(text: string, dxfs: string[]): string {
  if (!dxfs.length) return text;
  return text.replace(
    /\b(\w*[dD]xfId)\s*=\s*"(\d+)"/g,
    (_, name: string, index: string) => `${name}="${hash(dxfs[Number(index)] ?? index)}"`,
  );
}

/** A list's items as written (`raw`), or canonical. */
function listOf(xml: string, list: string, item: string, raw = false): string[] {
  const body = new RegExp(
    `<(?:\\w+:)?${list}\\b[^>]*?(?:/>|>([\\s\\S]*?)</(?:\\w+:)?${list}>)`,
  ).exec(xml)?.[1];
  if (!body) return [];
  return [
    ...body.matchAll(
      new RegExp(`<(?:\\w+:)?${item}\\b[^>]*?(?:/>|>[\\s\\S]*?</(?:\\w+:)?${item}>)`, 'g'),
    ),
  ].map((match) => (raw ? match[0] : canonicalXml(match[0])));
}

function stylesOf(pkg: Package): Styles {
  const xml = textOf(pkg, STYLES_PART) ?? '';
  const formats = new Map(
    [...xml.matchAll(/<(?:\w+:)?numFmt\b[^>]*>/g)].map((match) => {
      const attributes = attributesOf(match[0]);
      return [attributes.numFmtId, attributes.formatCode ?? ''] as const;
    }),
  );
  const fonts = listOf(xml, 'fonts', 'font');
  const fills = listOf(xml, 'fills', 'fill');
  const borders = listOf(xml, 'borders', 'border');
  const named = new Map(
    [...xml.matchAll(/<(?:\w+:)?cellStyle\b[^>]*>/g)].map((match) => {
      const attributes = attributesOf(match[0]);
      return [attributes.xfId, attributes.name ?? ''] as const;
    }),
  );
  // as written: their attributes are read
  const xfs = listOf(xml, 'cellXfs', 'xf', true);
  const whole: string[] = [];
  const beyond: string[] = [];
  for (const xf of xfs) {
    const attributes = attributesOf(/<[^>]*>/.exec(xf)?.[0] ?? '');
    const protection = canonicalXml(/<(?:\w+:)?protection\b[^>]*\/?>/.exec(xf)?.[0] ?? '');
    const style = named.get(attributes.xfId ?? '0') ?? '';
    const beyondText = [
      protection,
      attributes.quotePrefix === '1' ? 'quotePrefix' : '',
      style && style !== 'Normal' ? `style=${style}` : '',
      attributes.pivotButton === '1' ? 'pivotButton' : '',
    ]
      .filter(Boolean)
      .join(' ');
    beyond.push(beyondText);
    const numFmt = attributes.numFmtId ?? '0';
    // all the format says: what it points at, as what that is, and the rest of it as written
    // (which parts Excel is told to apply are left out: it applies what the format says)
    const own = canonicalXml(
      xf.replace(/\s(fontId|fillId|borderId|numFmtId|xfId|apply\w+)\s*=\s*("[^"]*"|'[^']*')/g, ''),
    );
    whole.push(
      [
        fonts[Number(attributes.fontId ?? 0)] ?? '',
        fills[Number(attributes.fillId ?? 0)] ?? '',
        borders[Number(attributes.borderId ?? 0)] ?? '',
        `numFmt=${formats.get(numFmt) ?? numFmt}`,
        `base=${style || `#${attributes.xfId ?? 0}`}`,
        own,
      ].join('|'),
    );
  }
  return { whole, beyond, dxfs: listOf(xml, 'dxfs', 'dxf') };
}

/** The shared strings that hold formatted runs, by number, canonical; empty when none does. */
function richStrings(pkg: Package): Map<number, string> {
  const out = new Map<number, string>();
  const xml = textOf(pkg, 'xl/sharedStrings.xml');
  if (!xml || !/<(?:\w+:)?(r|rPh)\b/.test(xml)) return out;
  let n = 0;
  for (const match of xml.matchAll(/<(?:\w+:)?si\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?si>)/g)) {
    // formatted runs, or phonetic guides
    if (/<(?:\w+:)?(r|rPh)\b/.test(match[1] ?? '')) out.set(n, canonicalXml(match[0]));
    n++;
  }
  return out;
}

const CELL_TAG = /<(?:\w+:)?c\b([^>]*?)(\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g;
const EXTRA_ATTRIBUTES = ['cm', 'vm', 'ph'] as const;

/**
 * What each cell of a sheet's part holds beyond its model: for one the
 * model has, what its format says that the model does not (protection, a
 * leading apostrophe, the named style), its value's metadata, and the
 * formatting within its text; for one the model leaves out (an empty cell
 * with a format), all its format says.
 */
function cellExtras(xml: string, rich: Map<number, string>): Record<string, string> {
  const out: Record<string, string> = {};
  for (const match of xml.matchAll(CELL_TAG)) {
    const attributes = attributesOf(`<c${match[1]}>`);
    const at = /^([A-Z]{1,3})(\d+)$/.exec(attributes.r ?? '');
    if (!at) continue;
    let c = 0;
    for (const ch of at[1]) c = c * 26 + ch.charCodeAt(0) - 64;
    const r = Number(at[2]);
    const key = cellKey(r, c);
    const s = Number(attributes.s ?? 0);
    const said: string[] = [];
    // the format, by number: compared as all it says (`cellStyles`)
    if (s) said.push(`f=${s}`);
    for (const name of EXTRA_ATTRIBUTES)
      if (attributes[name] !== undefined) said.push(`${name}=${attributes[name]}`);
    if (attributes.t === 's' && rich.size) {
      const index = Number(/<(?:\w+:)?v>(\d+)</.exec(match[3] ?? '')?.[1]);
      const runs = rich.get(index);
      if (runs) said.push(`runs ${runs}`);
    }
    if (said.length) out[key] = said.join(' ');
  }
  return out;
}

/** Column settings that say how a column looks or groups, its width left to the model. */
const COL_SETTINGS = ['style', 'hidden', 'outlineLevel', 'collapsed', 'phonetic'] as const;

/** A sheet's columns' settings but their widths, as runs; the style as the style it is. */
function colsOf(xml: string, styles: Styles): Array<[number, number, string]> {
  const out: Array<[number, number, string]> = [];
  for (const match of xml.matchAll(/<(?:\w+:)?col\b[^>]*>/g)) {
    const attributes = attributesOf(match[0]);
    const settings = COL_SETTINGS.filter(
      (name) =>
        attributes[name] !== undefined && attributes[name] !== '0' && attributes[name] !== 'false',
    )
      .map((name) =>
        name === 'style'
          ? `style=${styles.whole[Number(attributes.style)] ?? attributes.style}`
          : `${name}=${attributes[name]}`,
      )
      .join(' ');
    if (settings) out.push([Number(attributes.min), Number(attributes.max), settings]);
  }
  return out;
}

/** Each column's settings, in the later version's columns when `cols` maps them. */
function columnSettings(
  runs: Array<[number, number, string]>,
  cols?: { get(c: number): number | null },
): Map<number, string> {
  const out = new Map<number, string>();
  for (const [min, max, settings] of runs)
    for (let c = min; c <= Math.min(max, 16384); c++) {
      const at = cols ? cols.get(c) : c;
      if (at !== null) out.set(at, settings);
    }
  return out;
}

/**
 * Settings written as `name=value` joined by spaces, by name: split only
 * before the names given (a style's value holds spaces and `=` of its own).
 */
function settingsByName(text: string | undefined, names: readonly string[]): Map<string, string> {
  const before = new RegExp(` (?=(?:${names.join('|')})=)`);
  return new Map(
    (text ?? '')
      .split(before)
      .filter(Boolean)
      .map((pair) => [pair.slice(0, pair.indexOf('=')), pair.slice(pair.indexOf('=') + 1)]),
  );
}

/** A cell residue's parts by kind (`f=`, `cm=`, `vm=`, `ph=`, `runs`), less its format. */
function cellKinds(text: string | undefined): Map<string, string> {
  const out = new Map<string, string>();
  for (const part of (text ?? '').split(/ (?=f=|cm=|vm=|ph=|runs )/)) {
    const kind = /^(cm|vm|ph|runs)\b/.exec(part)?.[1];
    if (kind) out.set(kind, part);
  }
  return out;
}

/** What differs between two columns' settings, as a person calls it. */
function colPhrase(a: string | undefined, b: string | undefined): string[] {
  const [x, y] = [settingsByName(a, COL_SETTINGS), settingsByName(b, COL_SETTINGS)];
  const out = new Set<string>();
  for (const name of new Set([...x.keys(), ...y.keys()]))
    if (x.get(name) !== y.get(name))
      out.add(
        name === 'hidden'
          ? 'hidden columns'
          : name === 'style'
            ? 'column formatting'
            : name === 'phonetic'
              ? 'column settings'
              : 'grouped columns',
      );
  return [...out];
}

/** A sheet part's root and its blocks the model does not hold, for moving and comparing. */
function shellOf(xml: string, links: Map<string, string>): string {
  const blocks = blocksByKey(xml, SHEET_IN_MODEL);
  const root = /<(?:\w+:)?worksheet\b[^>]*>/.exec(xml)?.[0] ?? '<worksheet>';
  if (!blocks) return '';
  // the columns are compared column by column (colsOf)
  const inner = [...blocks.values()]
    .filter((block) => block.local !== 'cols')
    .map((block) => block.text)
    .join('');
  const resolved = inner.replace(
    /\b(r:(?:id|embed|link|pict))="([^"]*)"/g,
    (_, name: string, id: string) => `${name}="${links.get(id) ?? id}"`,
  );
  return `${root}${resolved}</worksheet>`;
}

/**
 * Puts a residue on a model, out of sight of everything but the diff: not
 * enumerable, so a model stays what it was for JSON, for a deep equality,
 * and for a copy made by spreading it (a model the engine derives, such as a
 * merge's, has none, and is compared on its model alone).
 */
export function attachResidue<T extends object>(model: T, residue: unknown): void {
  Object.defineProperty(model, 'residue', {
    value: residue,
    enumerable: false,
    writable: true,
    configurable: true,
  });
}

/** The workbook's residue, read from its package with its model (sheets' names as the model's). */
export function residueOf(
  pkg: Package,
  limits: Limits,
  model: WorkbookModel,
): WorkbookResidue | undefined {
  const parts = workbookParts(pkg, limits);
  if (!parts) return undefined;
  const sheetPaths = new Set(parts.sheets.values());
  const out: WorkbookResidue = {
    parts: {},
    partNames: {},
    notes: {},
    sheets: {},
    styles: {},
    workbook: {},
    cellStyles: [],
  };
  const styles = stylesOf(pkg);
  for (const name of pkg.names) {
    if (name.endsWith('/') || sheetPaths.has(name) || name === parts.workbook) continue;
    if (NOISE_PART.test(name)) continue;
    if (COMMENTS_PART.test(name)) {
      const shapes = noteShapes(pkg, name);
      if (shapes) out.notes[name] = [...shapes].toSorted();
      continue;
    }
    if (ACCOUNTED_PART.test(name)) continue;
    const bytes = pkg.content(name);
    if (!bytes) continue;
    const xml = /\.(xml|vml)$/i.test(name);
    const own = xml
      ? withDxfs(withoutStamp(name, withoutSavedNoise(name, textOf(pkg, name) ?? '')), styles.dxfs)
      : '';
    // a custom properties part holding only the stamp is as if it were not there
    if (xml && isOnlyStamp(name, own)) continue;
    // a positioned part kept as it is, to be moved before it is compared; the rest as a hash
    out.parts[name] = !xml ? hash(bytes) : POSITIONED.test(name) ? own : hash(canonicalXml(own));
    // and where it points outside the file: a linked workbook's path lives in its relationships
    const outside = relsKey(pkg, name, 'external');
    if (outside) out.parts[`${name}${OUTSIDE}`] = hash(outside);
    const sheet = [...owners(pkg, name, parts.sheets)][0];
    out.partNames[name] = { what: partName(pkg, name), ...(sheet ? { sheet } : {}) };
  }
  out.cellStyles = styles.whole;
  const rich = richStrings(pkg);
  for (const sheet of model.sheets) {
    const path = parts.sheets.get(sheet.name);
    const xml = path && textOf(pkg, path);
    if (!path || !xml) continue;
    const rows: Record<number, string> = {};
    for (const [r, settings] of rowSettings(xml))
      rows[r] = settings.replace(
        /(^| )s=(\d+)/,
        (_, lead: string, s: string) => `${lead}s=${styles.whole[Number(s)] ?? s}`,
      );
    out.sheets[sheet.name] = {
      shell: withDxfs(shellOf(xml, linksOf(pkg, path)), styles.dxfs),
      rows,
      cells: cellExtras(xml, rich),
      cols: colsOf(xml, styles),
    };
  }
  const stylesXml = textOf(pkg, STYLES_PART);
  const styleBlocks = stylesXml && blocksByKey(stylesXml, STYLES_MODELLED);
  if (styleBlocks)
    for (const [key, block] of styleBlocks)
      // how many a list holds is said by the list
      out.styles[key] = hash(
        canonicalBlock({
          ...block,
          text: withDxfs(block.text.replace(/\scount="\d*"/g, ''), styles.dxfs),
        }),
      );
  const workbookXml = textOf(pkg, parts.workbook);
  const workbookBlocks = workbookXml && blocksByKey(workbookXml, WORKBOOK_MODELLED);
  if (workbookBlocks) {
    const links = linksOf(pkg, parts.workbook);
    for (const [key, block] of workbookBlocks) {
      // the date system and precision as displayed are the model's (also-different.ts)
      const own =
        key === 'workbookPr' || key === 'calcPr'
          ? { ...block, text: block.text.replace(/\s(date1904|fullPrecision)="[^"]*"/g, '') }
          : block;
      out.workbook[key] = canonicalBlock(own, links);
    }
  }
  return out;
}

/**
 * A sheet's blocks whose items the parts tally counts (parts.ts SHEET_KINDS):
 * one added or removed whole is named there.
 */
const COUNTED_BLOCKS: Record<string, RegExp> = {
  hyperlinks: /<(?:\w+:)?hyperlink\b/,
  headerFooter: /<(?:\w+:)?(odd|even|first)(Header|Footer)\b/,
  controls: /<(?:\w+:)?control\b/,
  protectedRanges: /<(?:\w+:)?protectedRange\b/,
  autoFilter: /<(?:\w+:)?autoFilter\b/,
  sortState: /<(?:\w+:)?sortState\b/,
  ignoredErrors: /<(?:\w+:)?ignoredError\b/,
  cellWatches: /<(?:\w+:)?cellWatch\b/,
  scenarios: /<(?:\w+:)?scenario\b/,
  dataConsolidate: /<(?:\w+:)?dataConsolidate\b/,
  rowBreaks: /<(?:\w+:)?brk\b/,
  colBreaks: /<(?:\w+:)?brk\b/,
};

/** Parts of no kind the tally counts, as a person calls them. */
export const PART_PHRASES: Array<[RegExp, string]> = [
  [/^docProps\/core\.xml$/i, 'the document properties (title, subject, author, keywords)'],
  [/^docProps\/app\.xml$/i, 'the document properties (company, manager, template)'],
  [/^docProps\/custom\.xml$/i, 'the custom document properties'],
  [/^(xl|word)\/theme\//i, 'the theme (colours and fonts)'],
  [/^xl\/printerSettings\//i, 'the printer settings'],
];

/** A block's name as a person calls it. */
function blockName(key: string): string {
  const local = key.replace(/#\d+$/, '');
  // the widths are the model's (also-different.ts): what else differs of the columns
  if (local.startsWith('ext:'))
    return EXTENSION_NAMES[local.slice(4)] ?? `extension ${local.slice(4)}`;
  return BLOCK_NAMES[local] ?? local;
}

/** What differs between two rows' settings, as a person calls it. */
function rowPhrase(a: string | undefined, b: string | undefined): string[] {
  const [x, y] = [settingsByName(a, ROW_SETTINGS), settingsByName(b, ROW_SETTINGS)];
  const names = new Set([...x.keys(), ...y.keys()].filter((name) => x.get(name) !== y.get(name)));
  const out = new Set<string>();
  for (const name of names)
    out.add(
      name === 'hidden'
        ? 'hidden rows'
        : name === 'ht' || name === 'customHeight'
          ? 'row heights'
          : name === 'outlineLevel' || name === 'collapsed'
            ? 'grouped rows'
            : name === 's' || name === 'customFormat'
              ? 'row formatting'
              : 'row settings',
    );
  return [...out];
}

/** A cell's format, all it says, from its residue's `f=` (none: the first). */
function formatOf(extra: string | undefined, styles: string[]): string | undefined {
  const index = /(?:^| )f=(\d+)/.exec(extra ?? '')?.[1];
  return styles[Number(index ?? 0)] ?? index;
}

const CELL_FORMATS =
  'formats of cells beyond what the cell list shows (font, size, borders, alignment, protection, the format of an empty cell)';

/** What differs in a cell beyond its model, as a person calls it. */
function cellPhrase(a: string | undefined, b: string | undefined): string[] {
  const [x, y] = [cellKinds(a), cellKinds(b)];
  const out: string[] = [];
  for (const kind of new Set([...x.keys(), ...y.keys()]))
    if (x.get(kind) !== y.get(kind))
      out.push(
        kind === 'runs'
          ? 'formatting or phonetic guides within the text of cells'
          : kind === 'ph'
            ? 'phonetic guides in cells'
            : 'cell data types or pictures in cells',
      );
  return out;
}

const listed = (places: string[]): string =>
  places.length <= 3
    ? places.join(', ')
    : `${places.slice(0, 3).join(', ')} and ${places.length - 3} more`;

/**
 * The phrases for what two workbooks' packages hold differently beyond
 * their models, the earlier one's moved into the later one's layout by
 * `transforms` (by the earlier one's sheet names, lower-cased) and `pairs`
 * (the earlier sheet's name to the later one's). Empty when either has no
 * residue (a model the engine made, not read from a file).
 */
export function residueDifferences(
  a: WorkbookResidue | undefined,
  b: WorkbookResidue | undefined,
  pairs: Array<{ a: string; b: string; sheetA?: SheetModel; sheetB?: SheetModel }>,
  transforms: Map<string, SheetTransform>,
  maxDepth: number,
): string[] {
  if (!a || !b) return [];
  const out: string[] = [];
  const moves = Moves.of(transforms, maxDepth);
  // the parts
  const names = new Set([...Object.keys(a.parts), ...Object.keys(b.parts)]);
  for (const name of [...names].toSorted()) {
    const [x, y] = [a.parts[name], b.parts[name]];
    const base = name.endsWith(OUTSIDE) ? name.slice(0, -OUTSIDE.length) : name;
    const said = b.partNames[base] ?? a.partNames[base];
    const own = a.partNames[name]?.sheet;
    const moved =
      x !== undefined && !x.startsWith('#') && own !== undefined
        ? moves.partOf(name, x, () => own)
        : { text: x, exact: true };
    if (compared(moved.text) === compared(y)) continue;
    // a part the moves could not move exactly (columns inserted under a table): the same in all but where it is
    if (!moved.exact && withoutPlaces(moved.text) === withoutPlaces(y)) continue;
    if (base !== name) {
      if (a.parts[base] !== undefined && b.parts[base] !== undefined)
        out.push(`where ${said?.what ?? base} points outside the file`);
      continue;
    }
    const kind = partKindName(name);
    // a part of a kind the tally counts, added or removed: the tally names it (also-different.ts)
    if (kind && (x === undefined || y === undefined)) continue;
    const where = said?.sheet ? ` on “${said.sheet}”` : '';
    out.push(
      x === undefined
        ? `${said?.what ?? name} added${where}`
        : y === undefined
          ? `${said?.what ?? name} removed${where}`
          : kind
            ? `${said?.what ?? name}${where}`
            : (PART_PHRASES.find(([test]) => test.test(name))?.[1] ??
              `something else in the workbook (${name})`),
    );
  }
  // the format every cell without one of its own has
  if ((a.cellStyles[0] ?? '') !== (b.cellStyles[0] ?? ''))
    out.push('the default format of cells (font, size, borders, alignment)');
  // the notes' formatting and authors
  for (const name of new Set([...Object.keys(a.notes), ...Object.keys(b.notes)]))
    if ((a.notes[name] ?? []).join('\n') !== (b.notes[name] ?? []).join('\n'))
      out.push(`the formatting or authors of notes (${name})`);
  // each sheet: its blocks, its rows, its cells, in the later one's layout
  for (const pair of pairs) {
    const [x, y] = [a.sheets[pair.a], b.sheets[pair.b]];
    if (!x || !y) continue;
    const transform = transforms.get(pair.a.toLowerCase());
    const shellA = x.shell ? moves.sheet(x.shell, pair.a).xml : '';
    const blocksA = blocksByKey(shellA, new Set()) ?? new Map();
    const blocksB = blocksByKey(y.shell, new Set()) ?? new Map();
    for (const key of new Set([...blocksA.keys(), ...blocksB.keys()])) {
      const [blockA, blockB] = [blocksA.get(key), blocksB.get(key)];
      // added or removed whole, holding what the tally counts: the tally names it
      const counted = COUNTED_BLOCKS[key.replace(/#\d+$/, '')];
      if (counted && (!blockA || !blockB) && counted.test((blockA ?? blockB)?.text ?? '')) continue;
      if (canonicalBlock(blockA) !== canonicalBlock(blockB))
        out.push(
          BLOCK_NAMES[key.replace(/#\d+$/, '')] || key.startsWith('ext:')
            ? `the ${blockName(key)} on “${pair.b}”`
            : `something else on the sheet “${pair.b}” (${key})`,
        );
    }
    const colsA = columnSettings(x.cols ?? [], transform?.cols);
    const colsB = columnSettings(y.cols ?? []);
    const colPhrases = new Map<string, number[]>();
    for (const c of new Set([...colsA.keys(), ...colsB.keys()]))
      for (const phrase of colPhrase(colsA.get(c), colsB.get(c))) appendTo(colPhrases, phrase, c);
    for (const [phrase, cols] of colPhrases)
      out.push(
        `${phrase} on “${pair.b}” (column${cols.length > 1 ? 's' : ''} ${listed(cols.toSorted((p, q) => p - q).map(colToLetters))})`,
      );
    const rowsA = new Map<number, string>();
    for (const [r, settings] of Object.entries(x.rows)) {
      const at = transform ? transform.rows.get(Number(r)) : Number(r);
      if (at !== null) rowsA.set(at, settings);
    }
    const rowPhrases = new Map<string, number[]>();
    for (const r of new Set([...rowsA.keys(), ...Object.keys(y.rows).map(Number)]))
      for (const phrase of rowPhrase(rowsA.get(r), y.rows[r])) appendTo(rowPhrases, phrase, r);
    for (const [phrase, rows] of rowPhrases)
      out.push(
        `${phrase} on “${pair.b}” (row${rows.length > 1 ? 's' : ''} ${listed(rows.toSorted((p, q) => p - q).map(String))})`,
      );
    const movedKey = (key: string): string | undefined => {
      const [r, c] = key.split(':').map(Number);
      const atR = transform ? transform.rows.get(r) : r;
      const atC = transform ? transform.cols.get(c) : c;
      return atR === null || atC === null ? undefined : cellKey(atR, atC);
    };
    const cellsA = new Map<string, string>();
    for (const [key, extra] of Object.entries(x.cells)) {
      const to = movedKey(key);
      if (to) cellsA.set(to, extra);
    }
    // the earlier version's cells in the later one's places, made when a format differs
    let modelA: Map<string, CellModel> | undefined;
    const modelCellA = (key: string): CellModel | undefined => {
      if (!modelA) {
        modelA = new Map();
        for (const [at, cell] of Object.entries(pair.sheetA?.cells ?? {})) {
          const to = movedKey(at);
          if (to) modelA.set(to, cell);
        }
      }
      return modelA.get(key);
    };
    const cellPhrases = new Map<string, string[]>();
    const say = (phrase: string, key: string): void => {
      const [r, c] = key.split(':').map(Number);
      appendTo(cellPhrases, phrase, `${colToLetters(c)}${r}`);
    };
    for (const key of new Set([...cellsA.keys(), ...Object.keys(y.cells)])) {
      const [ea, eb] = [cellsA.get(key), y.cells[key]];
      for (const phrase of cellPhrase(ea, eb)) say(phrase, key);
      if (formatOf(ea, a.cellStyles) === formatOf(eb, b.cellStyles)) continue;
      // a format the cell list shows already: a cell added or removed, or its bold, italic, colours or number format changed
      const [ma, mb] = [modelCellA(key), pair.sheetB?.cells[key]];
      if (!ma !== !mb) continue;
      if (ma && mb && (ma.styleKey !== mb.styleKey || ma.numFmt !== mb.numFmt)) continue;
      say(CELL_FORMATS, key);
    }
    for (const [phrase, cells] of cellPhrases)
      out.push(`${phrase} on “${pair.b}” (${listed(cells)})`);
  }
  for (const [label, x, y] of [
    ['of the styles', a.styles, b.styles],
    ['of the workbook', a.workbook, b.workbook],
  ] as const)
    for (const key of new Set([...Object.keys(x), ...Object.keys(y)]))
      if (x[key] !== y[key])
        out.push(
          BLOCK_NAMES[key.replace(/#\d+$/, '')] || key.startsWith('ext:')
            ? `the ${blockName(key)} ${label}`
            : `something else ${label} (${key})`,
        );
  return out;
}

/** Adds `value` to the list `map` holds for `key`, made on the first. */
function appendTo<K, V>(map: Map<K, V[]>, key: K, value: V): void {
  const list = map.get(key);
  if (list) list.push(value);
  else map.set(key, [value]);
}
