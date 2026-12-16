/**
 * Main's sheets moved and removed, for the patch writer (patch.ts): the
 * workbook's <sheet> elements in the merged order, and what refers to a sheet
 * by its place moved with it (a defined name's sheet, the tabs a view shows
 * first and selected); a removed sheet's part taken out with every part only
 * it reached, their relationships and content types; the sheets' names in
 * the document properties. A part that stays and still names a removed
 * sheet (a chart's series, a pivot cache's source) is not rewritten here:
 * the write goes to the rebuild, which says what it drops.
 */
import type JSZip from 'jszip';
import { isInternalTarget } from '../common/relationships';
import { escapeXml, unescapeXml } from '../common/xml';
import { formOfNamespace, relationshipPrefixes, relationshipType } from '../common/namespaces';
import { must } from '../common/must';
import { setAttribute } from '../common/xml';
import { XmlText, type Splice, type XmlElement } from '../common/xml-edit';
import {
  folderOf,
  parseRelationships,
  readRels,
  relsPathFor,
  resolveTarget,
  type XlsxPackage,
} from './package';

/** The package's own relationships. */
const ROOT_RELS = '_rels/.rels';
const CONTENT_TYPES = '[Content_Types].xml';
const WORKSHEET_PART = /^xl\/worksheets\/[^/]+\.xml$/i;

/** A sheet of the merged file: Main's, by its name in Main's file, or one added, as its <sheet> element. */
export type SheetSlot = string | { element: string };

/**
 * The workbook part with its sheets in `order`: Main's own elements, and the
 * elements of sheets added; a sheet of Main's not in it is removed, with the
 * defined names scoped to it. What refers to a sheet by its place (a defined
 * name's sheet, the tabs a view shows first and selected) moves with it.
 * Null when the sheets are Main's, in Main's order.
 */
export function sheetsInOrder(
  workbookXml: string,
  order: readonly SheetSlot[],
  maxDepth: number,
): string | null {
  const part = new XmlText(
    workbookXml,
    [
      '*:workbook',
      '*:bookViews',
      '*:workbookView',
      '*:sheets',
      '*:sheet',
      '*:definedNames',
      '*:definedName',
    ],
    maxDepth,
  );
  const sheets = part.named('*:sheet');
  const first = sheets[0];
  const last = sheets.at(-1);
  if (!first || !last) return null;
  const names = sheets.map((element) => part.attribute(element, 'name') ?? '');
  if (names.length === order.length && names.every((name, i) => name === order[i])) return null;
  // Main's place of each sheet -> its place in the merged file (absent: removed)
  const placeOf = new Map<number, number>();
  for (const [i, name] of names.entries()) {
    const at = order.indexOf(name);
    if (at >= 0) placeOf.set(i, at);
  }
  const elementOf = new Map(names.map((name, i) => [name, sheets[i]] as const));
  const text = order
    .map((slot) =>
      typeof slot === 'string'
        ? part.outer(must(elementOf.get(slot), 'a sheet in the order is Main’s'))
        : slot.element,
    )
    .join('');
  const splices: Splice[] = [{ from: first.start, to: last.end, text }];
  const moved = (element: XmlElement, attribute: string, removed: 'drop' | 'first') => {
    const was = part.attribute(element, attribute);
    if (was === undefined) return;
    const now = placeOf.get(Number(was));
    if (now === undefined && removed === 'drop')
      splices.push({ from: element.start, to: element.end, text: '' });
    else if (String(now ?? 0) !== was)
      splices.push(part.setAttribute(element, attribute, String(now ?? 0)));
  };
  for (const name of part.named('*:definedName')) moved(name, 'localSheetId', 'drop');
  for (const view of part.named('*:workbookView')) {
    moved(view, 'activeTab', 'first');
    moved(view, 'firstSheet', 'first');
  }
  return part.spliced(splices);
}

/**
 * The document properties' sheet names (TitlesOfParts) in the merged order:
 * `order` holds each sheet's name as Main's file has it, an added sheet's
 * its own. A removed sheet's is taken out, an added one's written after the
 * others', and the counts that go with them follow: the list's size, and the
 * number of worksheets HeadingPairs gives.
 */
export function titlesInOrder(appXml: string, mainNames: string[], order: string[]): string {
  const titles = /<(\w+:)?TitlesOfParts\b[\s\S]*?<\/(?:\w+:)?TitlesOfParts>/.exec(appXml);
  if (!titles) return appXml;
  const sheetNames = new Set(mainNames.map((name) => escapeXml(name)));
  const seen = new Set<string>();
  let next = 0;
  let block = '';
  let at = 0;
  let lastSheet = -1;
  // the sheets' names come first, each once; the names of ranges after them stay
  for (const match of titles[0].matchAll(/<vt:lpstr>([^<]*)<\/vt:lpstr>/g)) {
    const text = match[1] ?? '';
    const index = match.index ?? 0;
    block += titles[0].slice(at, index);
    at = index + match[0].length;
    if (!sheetNames.has(text) || seen.has(text)) {
      block += match[0];
      continue;
    }
    seen.add(text);
    const name = order[next++];
    if (name !== undefined) block += `<vt:lpstr>${escapeXml(name)}</vt:lpstr>`;
    lastSheet = block.length;
  }
  block += titles[0].slice(at);
  if (next < order.length && lastSheet >= 0) {
    const rest = order
      .slice(next)
      .map((name) => `<vt:lpstr>${escapeXml(name)}</vt:lpstr>`)
      .join('');
    block = block.slice(0, lastSheet) + rest + block.slice(lastSheet);
  }
  const removed = mainNames.length - order.length;
  if (removed)
    block = block.replace(
      /(<vt:vector\b[^>]*\bsize=")(\d+)"/,
      (_, lead: string, size: string) => `${lead}${Number(size) - removed}"`,
    );
  let out = appXml.slice(0, titles.index) + block + appXml.slice(titles.index + titles[0].length);
  // HeadingPairs: the count after the first heading, when it is the worksheets' (Main's count)
  if (removed)
    out = out.replace(
      /(<(?:\w+:)?HeadingPairs\b[\s\S]*?<vt:i4>)(\d+)(<\/vt:i4>)/,
      (whole, lead: string, count: string, tail: string) =>
        Number(count) === mainNames.length ? `${lead}${order.length}${tail}` : whole,
    );
  return out;
}

/** Every part reachable from the package's relationships, with the relationship parts on the way. */
async function reachable(zip: JSZip, maxDepth: number): Promise<Set<string>> {
  const seen = new Set<string>();
  const queue: Array<[string, string]> = [[ROOT_RELS, '']];
  while (queue.length) {
    const [relsPath, dir] = queue.pop() ?? ['', ''];
    const xml = await zip.file(relsPath)?.async('string');
    if (xml === undefined) continue;
    seen.add(relsPath);
    for (const rel of parseRelationships(xml, maxDepth)) {
      if (!isInternalTarget(rel.mode) || !rel.target) continue;
      const target = resolveTarget(dir, rel.target);
      if (seen.has(target)) continue;
      seen.add(target);
      queue.push([relsPathFor(target), folderOf(target)]);
    }
  }
  return seen;
}

/** Text as a regular expression matches it, literally. */
const escape = (value: string): string =>
  value.replace(/[.*+?^${}()|[\]\\]/g, (char) => `\\${char}`);

/** Whether a part's text names the sheet, as a formula does (`Name!` or `'Name'!`). */
function namesSheet(text: string, name: string): boolean {
  const bare = escapeXml(name);
  const quoted = escapeXml(`'${name.replaceAll("'", "''")}'`);
  return new RegExp(
    `(?:^|[^\\w.'])${escape(bare)}!|${escape(quoted)}!|sheet="${escape(bare)}"`,
    'i',
  ).test(text);
}

/**
 * Takes Main's removed sheets out of the package: each sheet's relationship
 * from the workbook, then every part no longer reachable (the sheet, its
 * drawings, notes, tables...), with its relationships and content type. The
 * parts touched, or a refusal when a part that stays still names a removed
 * sheet.
 */
export async function removeSheetParts(
  zip: JSZip,
  workbookPath: string,
  removed: Array<{ name: string; path: string }>,
  maxDepth: number,
): Promise<{ touched: string[] } | { refusal: string }> {
  if (!removed.length) return { touched: [] };
  const before = await reachable(zip, maxDepth);
  const relsPath = relsPathFor(workbookPath);
  const dir = folderOf(workbookPath);
  let rels = (await zip.file(relsPath)?.async('string')) ?? '';
  for (const sheet of removed) {
    const part = new XmlText(rels, ['Relationships', 'Relationship'], maxDepth);
    const splices = part
      .named('Relationship')
      .filter(
        (element) => resolveTarget(dir, part.attribute(element, 'Target') ?? '') === sheet.path,
      )
      .map((element) => ({ from: element.start, to: element.end, text: '' }));
    rels = part.spliced(splices);
  }
  zip.file(relsPath, rels);
  const after = await reachable(zip, maxDepth);
  const gone = [...before].filter((path) => !after.has(path));
  // what stays must not name a removed sheet: its cells are the merge's, the rest is not rewritten
  for (const path of after) {
    if (path === workbookPath || path.endsWith('.rels') || !/\.(xml|vml)$/i.test(path)) continue;
    const raw = await zip.file(path)?.async('string');
    if (raw === undefined) continue;
    const text = WORKSHEET_PART.test(path)
      ? raw.replace(/<(\w+:)?sheetData\b[\s\S]*?<\/(?:\w+:)?sheetData>/, '')
      : raw;
    const named = removed.find((sheet) => namesSheet(text, sheet.name));
    if (named) return { refusal: `${path} refers to the removed sheet “${named.name}”` };
  }
  // a formula anywhere (a cell's, a name's) that reads a table on a removed sheet: Excel would make
  // it #REF!, which the merge's cells do not say
  const tables: string[] = [];
  for (const path of gone) {
    const xml = await zip.file(path)?.async('string');
    const name =
      xml && /^xl\/tables\//i.test(path)
        ? /<(?:\w+:)?table\b[^>]*\bdisplayName="([^"]+)"/.exec(xml)?.[1]
        : undefined;
    if (name) tables.push(name);
  }
  if (tables.length) {
    const read = new RegExp(`(?:^|[^\\w.])(${tables.map(escape).join('|')})\\[`, 'i');
    for (const path of after) {
      if (path.endsWith('.rels') || !/\.xml$/i.test(path)) continue;
      const found = read.exec((await zip.file(path)?.async('string')) ?? '')?.[1];
      if (found) return { refusal: `${path} reads the table “${found}” on a removed sheet` };
    }
  }
  for (const path of gone) zip.remove(path);
  const types = (await zip.file(CONTENT_TYPES)?.async('string')) ?? '';
  const part = new XmlText(types, ['Types', 'Override'], maxDepth);
  const goneSet = new Set(gone);
  const splices = part
    .named('Override')
    .filter((element) => goneSet.has(resolveTarget('', part.attribute(element, 'PartName') ?? '')))
    .map((element) => ({ from: element.start, to: element.end, text: '' }));
  if (splices.length) zip.file(CONTENT_TYPES, part.spliced(splices));
  return { touched: [relsPath, CONTENT_TYPES, ...gone] };
}

const WORKSHEET_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const SHARED_STRINGS_TYPE = /\/sharedStrings$/;

/** The splice that replaces an element's start tag. */
const openTag = (element: XmlElement, text: string): Splice => ({
  from: element.start,
  to: element.openEnd,
  text,
});

/** The draft's shared strings, each <si>'s content as written. */
async function sharedStringsOf(draft: XlsxPackage, maxDepth: number): Promise<string[]> {
  const rel = (await readRels(draft.zip, draft.workbookPath, maxDepth)).find((candidate) =>
    SHARED_STRINGS_TYPE.test(candidate.type ?? ''),
  );
  if (!rel) return [];
  const path = resolveTarget(folderOf(draft.workbookPath), rel.target);
  const xml = await draft.zip.file(path)?.async('string');
  if (xml === undefined) return [];
  const part = new XmlText(xml, ['sst', 'si'], maxDepth);
  return part.named('si').map((si) => part.inner(si));
}

/**
 * The draft's part of a sheet it added, made one of Main's package: every
 * style index (a cell's, a row's, a column's) Main's for the same format,
 * shared strings written in the cells (rich text as it is), its tab not
 * selected; its conditional formats and data validation left for the items
 * writer, which writes the model's. Refused when the sheet has parts of its
 * own (drawings, notes, tables, links, printer settings) or extensions,
 * which this does not bring.
 */
export async function addedSheetXml(
  draft: XlsxPackage,
  draftName: string,
  styleIndex: (index: string) => string | undefined,
  maxDepth: number,
  /** VBA code names Main's sheets have: the added sheet keeps the draft's only if it is free */
  takenCodeNames: ReadonlySet<string> = new Set(),
): Promise<{ xml: string } | { refusal: string }> {
  const path = must(draft.sheetPaths.get(draftName), 'the draft has the sheet it added');
  if ((await readRels(draft.zip, path, maxDepth)).length)
    return {
      refusal: `the sheet “${draftName}” the draft added has parts of its own (drawings, notes, tables or links)`,
    };
  const xml = (await draft.zip.file(path)?.async('string')) ?? '';
  const part = new XmlText(
    xml,
    [
      'worksheet',
      'sheetPr',
      'sheetViews',
      'sheetView',
      'cols',
      'col',
      'sheetData',
      'row',
      'c',
      'v',
      'conditionalFormatting',
      'dataValidations',
      'extLst',
    ],
    maxDepth,
  );
  if (part.root()?.name !== 'worksheet')
    return { refusal: `the sheet “${draftName}” the draft added is written in an unusual form` };
  if (part.named('extLst').length)
    return {
      refusal: `the sheet “${draftName}” the draft added has extensions (sparklines, newer rules)`,
    };
  const strings = await sharedStringsOf(draft, maxDepth);
  const splices: Splice[] = [];
  // a style index Main's table cannot take: the sheet is not brought in rather than lose a format
  let unplaced: string | undefined;
  const restyled = (
    element: XmlElement,
    attribute: string,
    changes: Record<string, string | null> = {},
  ) => {
    let text = part.attributeText(element);
    const was = part.attribute(element, attribute);
    if (was !== undefined) {
      const now = styleIndex(was);
      if (now === undefined) unplaced ??= was;
      text = setAttribute(text, attribute, now ?? null);
    }
    for (const [name, value] of Object.entries(changes)) text = setAttribute(text, name, value);
    return `<${element.name}${text}${element.empty ? '/>' : '>'}`;
  };
  for (const cell of part.named('c')) {
    const shared = part.attribute(cell, 't') === 's';
    if (!shared) {
      if (part.attribute(cell, 's') !== undefined) splices.push(openTag(cell, restyled(cell, 's')));
      continue;
    }
    const value = part.childOf(cell, 'v');
    const text = value ? part.textOf(value) : null;
    const si = text === null ? undefined : strings[Number(text)];
    if (si === undefined || cell.empty)
      return {
        refusal: `a cell on the sheet “${draftName}” the draft added names a missing string`,
      };
    splices.push(openTag(cell, restyled(cell, 's', { t: 'inlineStr' })));
    splices.push({ from: cell.openEnd, to: cell.closeStart, text: `<is>${si}</is>` });
  }
  for (const row of part.named('row'))
    if (part.attribute(row, 's') !== undefined) splices.push(openTag(row, restyled(row, 's')));
  for (const col of part.named('col'))
    if (part.attribute(col, 'style') !== undefined)
      splices.push(openTag(col, restyled(col, 'style')));
  for (const properties of part.named('sheetPr')) {
    const code = part.attribute(properties, 'codeName');
    if (code !== undefined && takenCodeNames.has(unescapeXml(code)))
      splices.push(part.setAttribute(properties, 'codeName', null));
  }
  for (const view of part.named('sheetView'))
    if (part.attribute(view, 'tabSelected') !== undefined)
      splices.push(part.setAttribute(view, 'tabSelected', null));
  for (const rules of [...part.named('conditionalFormatting'), ...part.named('dataValidations')])
    splices.push({ from: rules.start, to: rules.end, text: '' });
  if (unplaced !== undefined)
    return {
      refusal: `the format ${unplaced} of the sheet “${draftName}” the draft added could not be placed in Main’s style table`,
    };
  return { xml: part.spliced(splices) };
}

/**
 * A sheet added to Main's package: its part at a free path, a relationship
 * from the workbook and a content type. Returns the <sheet> element for the
 * workbook part (its state left to the items writer) and the parts touched.
 */
export async function addSheetPart(
  zip: JSZip,
  workbookPath: string,
  workbookXml: string,
  name: string,
  xml: string,
  maxDepth: number,
): Promise<{ element: string; path: string; touched: string[] } | { refusal: string }> {
  // the prefix bound to either form's relationships namespace (the fifteenth review, must 2)
  const [prefix] = relationshipPrefixes(/<(\w+:)?workbook\b[^>]*>/.exec(workbookXml)?.[0] ?? '');
  const form = formOfNamespace(
    /<(?:\w+:)?workbook\b[^>]*\bxmlns(?::\w+)?="([^"]*)"/.exec(workbookXml)?.[1],
  );
  const own = /<(\w+:)?workbook\b/.exec(workbookXml)?.[1] ?? '';
  if (!prefix) return { refusal: 'the workbook part names its sheets in an unusual form' };
  let n = 1;
  while (zip.file(`xl/worksheets/sheet${n}.xml`)) n++;
  const path = `xl/worksheets/sheet${n}.xml`;
  zip.file(path, xml);
  const relsPath = relsPathFor(workbookPath);
  const rels = (await zip.file(relsPath)?.async('string')) ?? '';
  const ids = new Set(parseRelationships(rels, maxDepth).map((rel) => rel.id));
  let r = 1;
  while (ids.has(`rIdSheet${r}`)) r++;
  const id = `rIdSheet${r}`;
  const target = resolveTarget('', path).startsWith(`${folderOf(workbookPath)}/`)
    ? path.slice(folderOf(workbookPath).length + 1)
    : `/${path}`;
  zip.file(
    relsPath,
    rels.replace(
      /<\/Relationships>\s*$/,
      `<Relationship Id="${id}" Type="${relationshipType(form, 'worksheet')}" Target="${target}"/></Relationships>`,
    ),
  );
  const types = (await zip.file(CONTENT_TYPES)?.async('string')) ?? '';
  zip.file(
    CONTENT_TYPES,
    types.replace(
      /<\/Types>\s*$/,
      `<Override PartName="/${path}" ContentType="${WORKSHEET_CONTENT_TYPE}"/></Types>`,
    ),
  );
  const sheetIds = [...workbookXml.matchAll(/\bsheetId="(\d+)"/g)].map((m) => Number(m[1]));
  const sheetId = Math.max(0, ...sheetIds) + 1;
  return {
    element: `<${own}sheet name="${escapeXml(name)}" sheetId="${sheetId}" ${prefix}:id="${id}"/>`,
    path,
    touched: [path, relsPath, CONTENT_TYPES],
  };
}
