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
 * check fails on the merged file for it (`unmergedOf`).
 *
 * Packages are compared as XML in a canonical form (attributes sorted,
 * namespace declarations, revision ids and whitespace between tags left
 * out), so a file Excel saved again is not a change in itself. View state
 * (the selected cell, the scroll position, the active sheet) is not a change.
 */
import { createHash } from 'node:crypto';
import type { Package } from '../common/archive';
import type { Limits } from '../common/limits';
import { attributesOf } from '../common/xml';
import { readWorkbook } from './workbook-package';
import { reach } from './carry';
import { workbookParts } from './items-read';
import { folderOf, parseRelationships, relsPathFor, resolveTarget } from './package';
import { partKindName } from './parts';
import { must } from '../common/must';
import { transformFormula, type SheetTransform } from './formula';
import { axisMapFromOrigins, keepsPositions, type MergePlan } from './plan';
import { WorksheetText } from './sheet-xml';
import {
  extensionSplices,
  objectAnchorSplices,
  shiftPivotCache,
  shiftPivotTable,
  shiftTable,
} from './shift-parts';
import {
  sheetRangeSplices,
  shiftChartFormulas,
  shiftControlFormulas,
  shiftDrawingAnchors,
  type ShiftRefs,
} from './shift-refs';

/** Parts the writers write from the model, or that are written afresh: not merged here. */
const MODELLED_PART =
  /^(\[Content_Types\]\.xml|.*\.rels|xl\/styles\.xml|xl\/sharedStrings\.xml|xl\/calcChain\.xml|docProps\/(core|app)\.xml|xl\/comments[^/]*\.xml|xl\/drawings\/[^/]*\.vml)$/i;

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
const SHEET_MODELLED = new Set([
  'dimension',
  'sheetData',
  'mergeCells',
  'conditionalFormatting',
  'dataValidations',
  'drawing',
  'legacyDrawing',
  'tableParts',
]);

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
const WORKBOOK_MODELLED = new Set([
  'fileVersion',
  'AlternateContent',
  'revisionPtr',
  'bookViews',
  'sheets',
  'definedNames',
  'calcPr',
  'fileRecoveryPr',
]);

/** Extensions of a sheet that the items merge writes: extended data validation and conditional formats. */
const MODELLED_EXTENSIONS = new Set([
  '{78C0D931-6437-407d-A8EE-F0AAD7539E65}',
  '{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}',
]);

/** What a block is, as a person would call it. */
const BLOCK_NAMES: Record<string, string> = {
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
const EXTENSION_NAMES: Record<string, string> = {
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
interface Block {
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
}

const UTF8 = new TextDecoder('utf-8');

function textOf(pkg: Package, name: string): string | undefined {
  const bytes = pkg.content(name);
  return bytes ? UTF8.decode(bytes).replace(/^﻿/, '') : undefined;
}

/** Attributes that say nothing about content: namespace declarations, revision ids, ignorable lists. */
const NOISE_ATTRIBUTE = /^(xmlns(:.*)?|mc:Ignorable|xr\d*:uid|xr\d*:revisionPtr)$/;

/** XML in a form that two saves of the same content share. */
export function canonicalXml(xml: string): string {
  return xml
    .replace(/<\?xml[^>]*\?>/, '')
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/>\s+</g, '><')
    .replace(
      /<([A-Za-z_][\w.:-]*)((?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>/g,
      (_, name: string, attrs: string, slash: string) => {
        const list = [...attrs.matchAll(/([^\s=]+)\s*=\s*("[^"]*"|'[^']*')/g)]
          .filter((match) => !NOISE_ATTRIBUTE.test(match[1]))
          .map(
            (match) =>
              `${match[1].replace(/^\w+:/, (prefix) => (prefix === 'r:' ? prefix : ''))}=${match[2].slice(1, -1)}`,
          )
          .toSorted();
        return `<${name.replace(/^\w+:/, '')}${list.map((a) => ` ${a}`).join('')}${slash}>`;
      },
    )
    .replace(/<\/\w+:/g, '</')
    .trim();
}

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
      else current = { local, start: match.index };
    }
    if (!selfClosing) depth++;
  }
  if (close < 0) return null;
  return { blocks, rootOpen, rootEnd, close };
}

function blockOf(xml: string, local: string, start: number, end: number): Block {
  return { key: local, local, text: xml.slice(start, end), start, end };
}

/** A part's blocks by key, extension lists split into their extensions. */
function blocksByKey(xml: string, modelled: Set<string>): Map<string, Block> | null {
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
        if (MODELLED_EXTENSIONS.has(uri)) continue;
        const start = block.start + (ext.index ?? 0);
        out.set(`ext:${uri}`, {
          key: `ext:${uri}`,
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

const canonicalBlock = (block: Block | undefined): string =>
  block
    ? canonicalXml(block.local === 'sheetViews' ? withoutViewState(block.text) : block.text)
    : '';

/** A content hash, the key the merged file's verdicts are kept under until it is read. */
const hashOf = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

/** The latest merged files' unmerged changes, by content hash (a few: the check reads each soon after the write). */
const unmergedByFile = new Map<string, string[]>();
const KEPT_FILES = 32;

/** What the merge that wrote `bytes` named as not merged; empty for any other file. */
export function unmergedOf(bytes: Uint8Array): string[] {
  if (!unmergedByFile.size) return [];
  return unmergedByFile.get(hashOf(bytes)) ?? [];
}

function remember(bytes: Uint8Array, unmerged: string[]): void {
  const key = hashOf(bytes);
  unmergedByFile.delete(key);
  unmergedByFile.set(key, unmerged);
  while (unmergedByFile.size > KEPT_FILES)
    unmergedByFile.delete(unmergedByFile.keys().next().value as string);
}

/** The part's relationships in a canonical form ('' when it has none). */
function relsKey(pkg: Package, part: string): string {
  const text = textOf(pkg, relsPathFor(part));
  if (!text) return '';
  return parseRelationships(text)
    .map(
      (rel) =>
        `${rel.id} ${rel.type} ${rel.mode ?? ''} ${rel.mode === 'External' ? rel.target : resolveTarget(folderOf(part), rel.target)}`,
    )
    .toSorted()
    .join('\n');
}

/** A part as a person would call it. */
function partName(pkg: Package, name: string): string {
  const kind = partKindName(name) ?? 'part';
  if (/^xl\/tables\//i.test(name)) {
    const tag = /<(?:\w+:)?table\b[^>]*>/.exec(textOf(pkg, name) ?? '')?.[0];
    const display = tag && attributesOf(tag).displayName;
    if (display) return `the ${kind} “${display}” (${name})`;
  }
  return `the ${kind} ${name}`;
}

/** The sheets (by name) whose relationships reach a part, in a package. */
function owners(pkg: Package, part: string, sheets: Map<string, string>): Set<string> {
  const out = new Set<string>();
  for (const [name, path] of sheets) {
    const reached = new Set<string>();
    reach(pkg, path, reached);
    if (reached.has(part)) out.add(name);
  }
  return out;
}

export async function mergeUnmodelled(input: UnmodelledInput): Promise<UnmodelledOutcome> {
  const { base, main, draft, limits } = input;
  const unmerged: string[] = [];
  const carried: string[] = [];
  const touchedParts: string[] = [];
  const verdicts = new Map<string, Verdict>();
  const result = readWorkbook(input.written, limits);
  const baseParts = workbookParts(base, limits);
  const mainParts = workbookParts(main, limits);
  const draftParts = workbookParts(draft, limits);
  const resultParts = workbookParts(result, limits);
  if (!baseParts || !mainParts || !draftParts || !resultParts)
    return { buffer: input.written, unmerged, carried, touchedParts: [] };
  const rebuilt = input.writer === 'rebuild';
  const moves = {
    base: new Moves(input.plan, 'base', limits.depth),
    main: new Moves(input.plan, 'main', limits.depth),
    branch: new Moves(input.plan, 'branch', limits.depth),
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
    const key = (pkg: Package, moved: Moved | undefined): string | undefined => {
      if (!moved) return undefined;
      return xml ? canonicalXml(moved.text) : hashOf(must(pkg.content(name), 'the part'));
    };
    const draftMoved = movedPart(draft, moves.branch, draftParts.sheets);
    const [b, m, d] = [
      key(base, movedPart(base, moves.base, baseParts.sheets)),
      key(main, movedPart(main, moves.main, mainParts.sheets)),
      key(draft, draftMoved),
    ];
    if (d === b || d === m) {
      if (m !== undefined)
        verdicts.set(name, { what: partName(main, name), want: 'main', canonicalWanted: m });
      continue;
    }
    const what = partName(d === undefined ? main : draft, name);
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
        : relsKey(main, name) !== relsKey(draft, name)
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
    zip.file(name, xml && draftMoved ? draftMoved.text : must(draft.content(name), 'the part'));
    touchedParts.push(name);
    changed = true;
    carried.push(what);
    verdicts.set(name, { what, want: 'draft', canonicalWanted: d });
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
      modelled: SHEET_MODELLED,
    });
  }
  pairs.push({
    what: 'of the workbook',
    paths: [baseParts.workbook, mainParts.workbook, draftParts.workbook, resultParts.workbook],
    order: WORKBOOK_ORDER,
    modelled: WORKBOOK_MODELLED,
  });
  const blockVerdicts: Array<{ path: string; key: string; verdict: Verdict }> = [];
  for (const pair of pairs) {
    const [basePath, mainPath, draftPath, resultPath] = pair.paths;
    // each side's part as it reads in the merged file's positions
    const read = (pkg: Package, path: string, sideMoves: Moves, name: string | undefined) => {
      const text = textOf(pkg, path);
      if (text === undefined) return null;
      const moved =
        name === undefined ? { xml: text, exact: () => true } : sideMoves.sheet(text, name);
      const blocks = blocksByKey(moved.xml, pair.modelled);
      return blocks && { blocks, exact: moved.exact };
    };
    const [b, m, d] = [
      read(base, basePath, moves.base, pair.names?.[0]),
      read(main, mainPath, moves.main, pair.names?.[1]),
      read(draft, draftPath, moves.branch, pair.names?.[2]),
    ];
    if (!b || !m || !d) continue;
    let resultXml = (await zip.file(resultPath)?.async('string'))?.replace(/^﻿/, '');
    if (resultXml === undefined) continue;
    const draftXml = textOf(draft, draftPath) ?? '';
    const keys = new Set([...b.blocks.keys(), ...m.blocks.keys(), ...d.blocks.keys()]);
    for (const key of keys) {
      const [cb, cm, cd] = [
        canonicalBlock(b.blocks.get(key)),
        canonicalBlock(m.blocks.get(key)),
        canonicalBlock(d.blocks.get(key)),
      ];
      const what = `the ${blockName(key)} ${pair.what}`;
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
      const block = d.blocks.get(key);
      const linked = (block?.text ?? m.blocks.get(key)?.text ?? '').match(/\b\w+:id="/);
      const why = rebuilt
        ? 'the file was rebuilt'
        : !d.exact(key)
          ? 'rows or columns it is about moved, and the engine cannot move it with them'
          : linked && relsKey(main, mainPath) !== relsKey(draft, draftPath)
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
      resultXml = spliced;
      carried.push(what);
      blockVerdicts.push({
        path: resultPath,
        key,
        verdict: { what, want: 'draft', canonicalWanted: cd },
      });
    }
    if (resultXml !== (await zip.file(resultPath)?.async('string'))?.replace(/^﻿/, '')) {
      zip.file(resultPath, resultXml);
      touchedParts.push(resultPath);
      changed = true;
    }
  }

  const buffer = changed ? await result.write(zip) : input.written;

  // the written file against what the rule expects: a difference nobody decided is named
  if (!rebuilt) {
    const written = changed ? readWorkbook(buffer, limits) : result;
    const differs = (verdict: Verdict): string =>
      `The merged file’s ${verdict.what.replace(/^the /, '')} is not ${verdict.want === 'main' ? 'Main’s' : 'the draft’s'}, as the merge decided.`;
    for (const [name, verdict] of verdicts) {
      const bytes = written.content(name);
      const now =
        bytes === undefined
          ? undefined
          : /\.(xml|vml)$/i.test(name)
            ? canonicalXml(UTF8.decode(bytes).replace(/^﻿/, ''))
            : hashOf(bytes);
      if (now !== verdict.canonicalWanted) unmerged.push(differs(verdict));
    }
    for (const { path, key, verdict } of blockVerdicts) {
      const text = textOf(written, path);
      const blocks = text === undefined ? null : blocksByKey(text, new Set());
      if (!blocks) continue;
      if (canonicalBlock(blocks.get(key)) !== verdict.canonicalWanted)
        unmerged.push(differs(verdict));
    }
  }
  if (unmerged.length) remember(buffer, unmerged);
  return { buffer, unmerged, carried, touchedParts };
}

function blockName(key: string): string {
  if (key.startsWith('ext:')) {
    const uri = key.slice(4);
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
  const blocks = blocksByKey(xml, modelled) ?? new Map<string, Block>();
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
  'oleObjects',
  'controls',
  'ext:{05C60535-1F16-4fd2-B633-F4F36F0B64E0}',
]);

/** What a part or block reads as once moved into the merged file's positions, and whether that is exact. */
interface Moved {
  text: string;
  exact: boolean;
}

/** How one side's rows and columns sit in the merged file, sheet by sheet (by that side's sheet names). */
class Moves {
  readonly transforms = new Map<string, SheetTransform>();
  private readonly colsMoved = new Set<string>();
  readonly shift: ShiftRefs;

  constructor(
    plan: MergePlan,
    side: Side,
    private readonly maxDepth: number,
  ) {
    for (const sheet of plan.sheets) {
      const name =
        side === 'base' ? sheet.baseName : side === 'main' ? sheet.mainName : sheet.branchName;
      if (!name) continue;
      const rowsKept = keepsPositions(sheet.rows, side);
      const colsKept = keepsPositions(sheet.cols, side);
      if (rowsKept && colsKept && name === sheet.name) continue;
      const length = (origins: MergePlan['sheets'][number]['rows']): number =>
        origins.reduce((last, origin) => Math.max(last, origin[side] ?? 0), 0);
      this.transforms.set(name.toLowerCase(), {
        newName: sheet.name,
        rows: axisMapFromOrigins(sheet.rows, side, length(sheet.rows)),
        cols: axisMapFromOrigins(sheet.cols, side, length(sheet.cols)),
      });
      if (!colsKept) this.colsMoved.add(name.toLowerCase());
    }
    this.shift = (text, own) =>
      transformFormula(text, own, (name) => this.transforms.get(name.toLowerCase()));
  }

  get none(): boolean {
    return !this.transforms.size;
  }

  /** A part moved: tables, pivot tables and drawings with their sheet's rows, charts and pivot caches with every sheet's. */
  part(name: string, text: string, pkg: Package, sheets: Map<string, string>): Moved {
    if (this.none) return { text, exact: true };
    const own = (): string | undefined => [...owners(pkg, name, sheets)][0];
    const settled = (out: { xml: string } | { refusal: string } | string | null): Moved =>
      out === null || (typeof out !== 'string' && 'refusal' in out)
        ? { text, exact: false }
        : { text: typeof out === 'string' ? out : out.xml, exact: true };
    if (/^xl\/(tables|pivotTables|drawings)\/[^/]+\.xml$/i.test(name)) {
      const sheet = own();
      const transform = sheet && this.transforms.get(sheet.toLowerCase());
      if (!sheet || !transform) return { text, exact: true };
      if (this.colsMoved.has(sheet.toLowerCase())) return { text, exact: false };
      if (/^xl\/tables\//i.test(name))
        return settled(shiftTable(text, sheet, transform.rows, this.shift, this.maxDepth));
      if (/^xl\/pivotTables\//i.test(name))
        return settled(shiftPivotTable(text, sheet, transform.rows, this.shift, this.maxDepth));
      return settled(shiftDrawingAnchors(text, transform.rows, this.maxDepth));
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
    // a part the engine does not know the positions of
    return { text, exact: false };
  }

  /** A sheet part with the blocks the shift knows moved, and which blocks are exact once moved. */
  sheet(xml: string, name: string): { xml: string; exact: (key: string) => boolean } {
    const whole = { xml, exact: () => true };
    if (this.none) return whole;
    const transform = this.transforms.get(name.toLowerCase());
    // another sheet's rows moved: what refers to it moves; positions of this sheet stay
    const worksheet = new WorksheetText(xml, this.maxDepth);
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
        if (this.colsMoved.has(name.toLowerCase())) return false;
        return ok && SHIFTED.has(key.startsWith('ext:') ? key : local);
      },
    };
  }
}
