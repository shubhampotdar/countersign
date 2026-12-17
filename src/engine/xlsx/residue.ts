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
import { isInternalTarget } from '../common/relationships';
import type { Package } from '../common/archive';
import { canonicalXml } from '../common/canonical-xml';
import type { Limits } from '../common/limits';
import { withoutSavedNoise } from '../common/saved-noise';
import { attributesOf } from '../common/xml';
import { colToLetters } from './a1';
import type { SheetTransform } from './formula';
import { workbookParts } from './items-read';
import { folderOf, parseRelationships, relsPathFor, resolveTarget } from './package';
import { partKindName } from './parts';
import { ROW_SETTINGS, rowSettings } from './row-attributes';
import { stylesOf, type Styles } from './style-formats';
import { isOnlyStamp, withoutStamp } from './stamp-noise';
import { cellKey, type CellModel, type SheetModel } from './types';
import {
  BLOCK_NAMES,
  blocksByKey,
  canonicalBlock,
  COMMENTS_PART,
  EXTENSION_NAMES,
  linksOf,
  linksResolved,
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
  /**
   * each sheet's notes' formatting and authors (their text is modelled), by
   * the sheet's name: a comments part's own name differs from file to file
   */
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
  /^xl\/(tables|pivotTables|drawings|charts|ctrlProps|pivotCache|threadedComments)\/[^/]+\.xml$|^xl\/drawings\/[^/]+\.vml$/i;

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
  text === undefined || text.startsWith('#') ? text : canonicalXml(withoutRefreshMark(text));

/**
 * A pivot cache without its mark to refresh on opening: the writer sets it on
 * every cache whose source it moved, or that it carried saved before a
 * refresh (unmodelled.ts `refreshKept`), so it is no change of a side's to
 * compare (the fourteenth review, minor 1: the draft's carried cache read as
 * not carried for the mark alone).
 */
const withoutRefreshMark = (text: string): string =>
  text.replace(/(<(?:\w+:)?pivotCacheDefinition\b[^>]*?)\s+refreshOnLoad="(?:1|true)"/, '$1');

/** A part's text with every place in it left out: cell references, and a drawing's anchor cells. */
const withoutPlaces = (text: string | undefined): string | undefined =>
  compared(text)
    ?.replace(/\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?/g, '·')
    .replace(/<(\w+:)?(col|row|colOff|rowOff|Row|Column)>\d+</g, '<$1$2>·<')
    .replace(/<(\w+:)?Anchor>[^<]*</g, '<$1Anchor>·<');

/** What the noise list leaves out of a part beyond the saved noise: the thumbnail, Countersign's stamp. */
const NOISE_PART = /^docProps\/thumbnail\.\w+$/i;

// Countersign's stamp, left out of comparisons: its own module, as unmodelled.ts needs it too
export { isOnlyStamp, withoutStamp, withoutStampProperties } from './stamp-noise';

/** A text with each differential format it names by number (`…dxfId`) named by what that format says. */
function withDxfs(text: string, dxfs: string[]): string {
  if (!dxfs.length) return text;
  return text.replace(
    /\b(\w*[dD]xfId)\s*=\s*"(\d+)"/g,
    (_, name: string, index: string) => `${name}="${hash(dxfs[Number(index)] ?? index)}"`,
  );
}

/** A phonetic guide or its settings within a text. */
const PHONETIC = /<(?:\w+:)?(rPh|phoneticPr)\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:\w+:)?\1>)/g;

/**
 * A text's phonetic guides and their settings, canonical; undefined when it
 * has no guide. Its
 * formatted runs are the model's (a cell's content, rich-text.ts), so they
 * are not here, and a shared string and the same text written in its cell
 * read alike.
 */
function phoneticOf(inner: string): string | undefined {
  // the settings alone, which Excel writes on many a text, guide nothing
  if (!/<(?:\w+:)?rPh\b/.test(inner)) return undefined;
  const guides = [...inner.matchAll(PHONETIC)].map((match) => canonicalXml(match[0]));
  return guides.length ? guides.join('') : undefined;
}

/** The shared strings that hold phonetic guides, by number; empty when none does. */
function richStrings(pkg: Package): Map<number, string> {
  const out = new Map<number, string>();
  const xml = textOf(pkg, 'xl/sharedStrings.xml');
  if (!xml || !/<(?:\w+:)?rPh\b/.test(xml)) return out;
  let n = 0;
  for (const match of xml.matchAll(/<(?:\w+:)?si\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?si>)/g)) {
    const guides = phoneticOf(match[1] ?? '');
    if (guides) out.set(n, guides);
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
    if (attributes.t === 'inlineStr') {
      const runs = phoneticOf(match[3] ?? '');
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
const splitters = new Map<readonly string[], RegExp>();

function settingsByName(text: string | undefined, names: readonly string[]): Map<string, string> {
  let before = splitters.get(names);
  if (!before) {
    before = new RegExp(` (?=(?:${names.join('|')})=)`);
    splitters.set(names, before);
  }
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
  if (a === b) return [];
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
  // the links by what they point at, escaped: the shell is read as XML again (Moves.sheet)
  return `${root}${linksResolved(inner, links)}</worksheet>`;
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

/**
 * Puts a residue on a model that is built only when something first asks for
 * it (a comparison, a merge's check): reading a workbook to write it or
 * recalculate it never does, and the residue's memory is spent only where it
 * is used. Out of sight as `attachResidue` puts it.
 */
export function attachResidueWhenAsked<T extends object>(model: T, build: () => unknown): void {
  Object.defineProperty(model, 'residue', {
    get: () => {
      const residue = build();
      attachResidue(model, residue);
      return residue;
    },
    enumerable: false,
    configurable: true,
  });
}

/**
 * What a sheet's cells' formats are read from (cell-format.ts): the workbook's
 * formats and each sheet's cell residue, each read when first asked, without
 * the rest of the residue. The residue, built later, reuses what was read.
 */
export interface FormatSource {
  parts: NonNullable<ReturnType<typeof workbookParts>>;
  styles: Styles;
  /** the shared strings that hold phonetic guides */
  rich(): Map<number, string>;
  /** a sheet's cell residue (`cellExtras`); undefined when the sheet has no part */
  cellsOf(name: string): Record<string, string> | undefined;
}

/** A workbook's format source; undefined when the package has no workbook to read. */
export function formatSource(pkg: Package, limits: Limits): FormatSource | undefined {
  const parts = workbookParts(pkg, limits);
  if (!parts) return undefined;
  let rich: Map<number, string> | undefined;
  const cells = new Map<string, Record<string, string> | undefined>();
  const source: FormatSource = {
    parts,
    styles: stylesOf(pkg),
    rich: () => (rich ??= richStrings(pkg)),
    cellsOf(name) {
      if (!cells.has(name)) {
        const path = parts.sheets.get(name);
        const xml = path && textOf(pkg, path);
        cells.set(name, path && xml ? cellExtras(xml, source.rich()) : undefined);
      }
      return cells.get(name);
    },
  };
  return source;
}

/** The workbook's residue, read from its package, its sheets named as the model names them. */
export function residueOf(
  pkg: Package,
  limits: Limits,
  sheetNames: readonly string[],
  given?: FormatSource,
): WorkbookResidue | undefined {
  const source = given ?? formatSource(pkg, limits);
  if (!source) return undefined;
  const { parts } = source;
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
  const { styles } = source;
  // each comments part's sheet, by the sheet's relationship to it
  const notesSheet = new Map<string, string>();
  for (const [sheet, path] of parts.sheets)
    for (const rel of parseRelationships(pkg.text(relsPathFor(path)) ?? '', limits.depth))
      if (isInternalTarget(rel.mode) && (rel.type ?? '').endsWith('/comments'))
        notesSheet.set(resolveTarget(folderOf(path), rel.target), sheet);
  for (const name of pkg.names) {
    if (name.endsWith('/') || sheetPaths.has(name) || name === parts.workbook) continue;
    if (NOISE_PART.test(name)) continue;
    if (COMMENTS_PART.test(name)) {
      const shapes = noteShapes(pkg, name);
      if (shapes) out.notes[notesSheet.get(name) ?? name] = [...shapes].toSorted();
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
  for (const name of sheetNames) {
    const path = parts.sheets.get(name);
    const xml = path && textOf(pkg, path);
    if (!path || !xml) continue;
    const rows: Record<number, string> = {};
    for (const [r, settings] of rowSettings(xml))
      rows[r] = settings.replace(
        /(^| )s=(\d+)/,
        (_, lead: string, s: string) => `${lead}s=${styles.whole[Number(s)] ?? s}`,
      );
    out.sheets[name] = {
      shell: withDxfs(shellOf(xml, linksOf(pkg, path)), styles.dxfs),
      rows,
      cells: source.cellsOf(name) ?? {},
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
      // the date system and precision as displayed are the model's (also-different.ts); the
      // request to recalculate and the version that calculated are a writer's own marks
      const own =
        key === 'workbookPr' || key === 'calcPr'
          ? {
              ...block,
              text: block.text.replace(
                /\s(date1904|fullPrecision|fullCalcOnLoad|calcId)="[^"]*"/g,
                '',
              ),
            }
          : block;
      // a calculation setting that says nothing else is none
      if (key === 'calcPr' && /^<(?:\w+:)?calcPr\s*\/>$/.test(own.text.trim())) continue;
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
          ? 'phonetic guides within the text of cells'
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
 * residue (a model the engine made, not read from a file). A phrase
 * that lists columns, rows or cells (the first three) has the whole list
 * in `places`, when given.
 */
export function residueDifferences(
  a: WorkbookResidue | undefined,
  b: WorkbookResidue | undefined,
  pairs: Array<{ a: string; b: string; sheetA?: SheetModel; sheetB?: SheetModel }>,
  transforms: Map<string, SheetTransform>,
  maxDepth: number,
  places?: Map<string, string[]>,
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
  // by the later one's sheet names; a sheet only one has is the sheet's difference, not its notes'
  const renamed = new Map(pairs.map((pair) => [pair.a, pair.b]));
  const notesA = new Map(
    Object.entries(a.notes).flatMap(([sheet, shapes]) => {
      const to = renamed.get(sheet);
      return to === undefined ? [] : [[to, shapes] as const];
    }),
  );
  const paired = new Set(renamed.values());
  for (const sheet of new Set([...notesA.keys(), ...Object.keys(b.notes)]))
    if (
      paired.has(sheet) &&
      (notesA.get(sheet) ?? []).join('\n') !== (b.notes[sheet] ?? []).join('\n')
    )
      out.push(`the formatting or authors of notes on “${sheet}”`);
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
    for (const [phrase, cols] of colPhrases) {
      const letters = cols.toSorted((p, q) => p - q).map(colToLetters);
      const said = `${phrase} on “${pair.b}” (column${cols.length > 1 ? 's' : ''} ${listed(letters)})`;
      out.push(said);
      places?.set(said, letters);
    }
    const rowsA = new Map<number, string>();
    for (const [r, settings] of Object.entries(x.rows)) {
      const at = transform ? transform.rows.get(Number(r)) : Number(r);
      if (at !== null) rowsA.set(at, settings);
    }
    const rowPhrases = new Map<string, number[]>();
    for (const r of new Set([...rowsA.keys(), ...Object.keys(y.rows).map(Number)]))
      for (const phrase of rowPhrase(rowsA.get(r), y.rows[r])) appendTo(rowPhrases, phrase, r);
    for (const [phrase, rows] of rowPhrases) {
      const numbers = rows.toSorted((p, q) => p - q).map(String);
      const said = `${phrase} on “${pair.b}” (row${rows.length > 1 ? 's' : ''} ${listed(numbers)})`;
      out.push(said);
      places?.set(said, numbers);
    }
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
      // a format the cell list shows already: a cell either version has (cell-format.ts answers for it)
      const [ma, mb] = [modelCellA(key), pair.sheetB?.cells[key]];
      if (ma || mb) continue;
      say(CELL_FORMATS, key);
    }
    for (const [phrase, cells] of cellPhrases) {
      const said = `${phrase} on “${pair.b}” (${listed(cells)})`;
      out.push(said);
      places?.set(said, cells);
    }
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
