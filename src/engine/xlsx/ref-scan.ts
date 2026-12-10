/**
 * References, default deny (guard B of the fifth review). After rows move on
 * a sheet, every part of the package is read for anything that reads as a
 * reference to that sheet: a sheet-qualified reference anywhere, and a bare
 * one (A5, A5:C9, a list of them) in the parts the sheet owns or beside a
 * `sheet` attribute naming it. Each one found in a place the shift does not
 * cover (KNOWN) is named, so a place nobody listed reaches a person as "these
 * still point at the old rows", never as a silent stale link.
 *
 * The cells themselves are not read here: their formulas are what the shift
 * is built around (formula.ts), and their values are not references.
 */
import type { Package } from '../common/archive';
import { unescapeXml } from '../common/xml';
import { reach } from './carry';

/** The places the patch writer moves with the rows, by part kind, element and attribute ('#' for the text). */
const KNOWN = new Set(
  [
    // the sheet's own ranges, rules and links (shift-refs.ts, shift-parts.ts)
    'worksheet dimension ref',
    'worksheet mergeCell ref',
    'worksheet conditionalFormatting sqref',
    'worksheet formula #',
    'worksheet formula1 #',
    'worksheet formula2 #',
    'worksheet dataValidation sqref',
    'worksheet hyperlink ref',
    'worksheet hyperlink location',
    'worksheet cfvo val',
    'worksheet autoFilter ref',
    'worksheet sortState ref',
    'worksheet sortCondition ref',
    'worksheet protectedRange sqref',
    'worksheet ignoredError sqref',
    'worksheet cellWatch r',
    'worksheet scenarios sqref',
    'worksheet inputCells r',
    'worksheet dataRef ref',
    // extensions: x14 rules and validations, sparklines (xm:f, xm:sqref)
    'worksheet f #',
    'worksheet sqref #',
    // where the window looks and what is selected: view state, which the merge ignores
    'worksheet selection sqref',
    'worksheet selection activeCell',
    'worksheet pane topLeftCell',
    'worksheet sheetView topLeftCell',
    'workbook definedName #',
    'table table ref',
    'table autoFilter ref',
    'table sortState ref',
    'table sortCondition ref',
    'table calculatedColumnFormula #',
    'table totalsRowFormula #',
    'pivotTable location ref',
    'pivotCache worksheetSource ref',
    'chart f #',
    'comments comment ref',
    'threadedComments threadedComment ref',
    'ctrlProp formControlPr fmlaLink',
    'ctrlProp formControlPr fmlaRange',
    'ctrlProp formControlPr fmlaGroup',
    'ctrlProp formControlPr fmlaTxbx',
    'vml FmlaLink #',
    'vml FmlaRange #',
    'vml FmlaGroup #',
    'vml FmlaTxbx #',
  ].map((key) => key.toLowerCase()),
);

/**
 * Parts holding no reference to a cell of this workbook: text, styles and
 * themes, properties, the calculation chain (dropped when rows move), links
 * to other workbooks (their addresses are the other workbook's), custom XML
 * (data an add-in keeps), and what is not XML.
 */
const NO_REFERENCES =
  /^(\[Content_Types\]\.xml|.*\.rels|xl\/sharedStrings\.xml|xl\/styles\.xml|xl\/theme\/.*|docProps\/.*|xl\/calcChain\.xml|xl\/externalLinks\/.*|customXml\/.*)$/i;
const XML_PART = /\.(xml|vml)$/i;

const KIND: Array<[kind: string, test: RegExp]> = [
  ['worksheet', /^xl\/worksheets\/[^/]+\.xml$/i],
  ['table', /^xl\/tables\/table[^/]*\.xml$/i],
  ['pivotTable', /^xl\/pivotTables\/[^/]+\.xml$/i],
  ['pivotCache', /^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/i],
  ['chart', /^xl\/charts\/chart[^/]*\.xml$/i],
  ['threadedComments', /^xl\/threadedComments\/[^/]+\.xml$/i],
  ['comments', /^xl\/comments[^/]*\.xml$/i],
  ['ctrlProp', /^xl\/ctrlProps\/[^/]+\.xml$/i],
  ['vml', /\.vml$/i],
];

const kindOf = (part: string, workbook: string): string =>
  part === workbook ? 'workbook' : (KIND.find(([, test]) => test.test(part))?.[0] ?? 'part');

/** A sheet-qualified reference: 'Sheet name'!A5 or Sheet1!A5:C9, whole rows and columns too; not [1]Sheet1!A5. */
const QUALIFIED =
  /(?<![\]\w.'])(?:'((?:[^']|'')+)'|([A-Za-z_À-￿][\w.À-￿]*))!(?=\$?[A-Za-z]{1,3}\$?\d|\$?[A-Za-z]{1,3}:|\$?\d+:)/g;
const CELL = String.raw`\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?`;
/** A bare reference or a list of them, the whole value: A5, $A$5:C9, "A1 B2:C3". */
const BARE = new RegExp(`^${CELL}(?: ${CELL})*$`);

const TOKEN =
  /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[([\s\S]*?)\]\]>|<(\/)?([A-Za-z_][\w.:-]*)((?:\s+[^\s=>/]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/)?>|([^<]+)/g;
const ATTRIBUTE = /([^\s=>/]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;

/** Attributes that never hold a reference, whatever they look like (FF000000 is a colour, not a cell). */
const NOT_REFERENCES = new Set(['sheet', 'rgb', 'uid', 'id', 'guid', 'xr:uid']);

const local = (name: string): string => name.slice(name.indexOf(':') + 1);

/** Whether `value` refers to one of `moved` (lower-cased names), qualified or, where `bare` allows, bare. */
function refersTo(value: string, moved: ReadonlySet<string>, bare: boolean): boolean {
  for (const match of value.matchAll(QUALIFIED)) {
    const name = (match[1]?.replace(/''/g, "'") ?? match[2]).toLowerCase();
    if (moved.has(name)) return true;
  }
  return bare && BARE.test(value.trim());
}

/** The <sheetData> of a worksheet left out: its cells are the shift's own business. */
function withoutCells(xml: string): string {
  const start = xml.search(/<(\w+:)?sheetData[\s>]/);
  if (start < 0) return xml;
  const end = xml.search(/<\/(\w+:)?sheetData>/);
  return end < 0 ? xml.slice(0, start) : xml.slice(0, start) + xml.slice(end);
}

/**
 * The places of the package that refer to the rows of `moved` sheets and that
 * the shift does not move: each as the part and the element (and attribute),
 * once. `sheetPaths` maps each sheet's name to its worksheet part.
 */
export function unshiftedReferences(
  pkg: Package,
  workbookPath: string,
  sheetPaths: ReadonlyMap<string, string>,
  moved: readonly string[],
): string[] {
  const names = new Set(moved.map((name) => name.toLowerCase()));
  if (!names.size) return [];
  // the parts a moved sheet owns: what its relationships reach
  const owned = new Set<string>();
  for (const [name, path] of sheetPaths) if (names.has(name.toLowerCase())) reach(pkg, path, owned);
  const found = new Set<string>();
  for (const part of pkg.names) {
    if (!XML_PART.test(part) || NO_REFERENCES.test(part)) continue;
    const kind = kindOf(part, workbookPath);
    // read as text by the token pattern below, not parsed: a part the strict scan did not read is read too
    let xml = pkg.parsable(part) ? pkg.text(part) : pkg.content(part)?.toString('utf8');
    if (xml === undefined) continue;
    if (kind === 'worksheet') xml = withoutCells(xml);
    const ownedPart = owned.has(part);
    const stack: string[] = [];
    const report = (element: string, attribute: string | null): void => {
      const key = `${kind} ${element} ${attribute ?? '#'}`.toLowerCase();
      if (!KNOWN.has(key)) found.add(`${part} <${element}${attribute ? ' ' + attribute : ''}>`);
    };
    for (const token of xml.matchAll(TOKEN)) {
      const [, cdata, closing, tag, attributes, empty, text] = token;
      if (tag !== undefined) {
        const element = local(tag);
        if (closing) {
          stack.pop();
          continue;
        }
        const values = [...(attributes ?? '').matchAll(ATTRIBUTE)].map(
          (match) => [match[1], unescapeXml(match[2] ?? match[3] ?? '')] as const,
        );
        // a bare range beside a sheet attribute naming a moved sheet (a pivot cache's source)
        const beside = values.some(
          ([name, value]) => local(name) === 'sheet' && names.has(value.toLowerCase()),
        );
        for (const [name, value] of values) {
          if (name.startsWith('xmlns') || NOT_REFERENCES.has(local(name))) continue;
          if (refersTo(value, names, ownedPart || beside)) report(element, local(name));
        }
        if (!empty) stack.push(element);
        continue;
      }
      const content = cdata ?? (text === undefined ? undefined : unescapeXml(text));
      const element = stack[stack.length - 1];
      // text a person reads (shared and inline strings, drawing text) is never a reference
      if (content === undefined || element === undefined || element === 't' || element === 'v')
        continue;
      if (refersTo(content, names, ownedPart)) report(element, null);
    }
  }
  return [...found];
}

/** Said when the scan finds places: which, ten at most. */
export function unshiftedNotice(moved: readonly string[], places: readonly string[]): string {
  const shown = places.slice(0, 10).join('; ');
  const more = places.length > 10 ? `; and ${places.length - 10} more` : '';
  const sheets = moved.map((name) => `“${name}”`).join(', ');
  return `Rows moved on ${sheets}, but these places in the file refer to its rows and are not moved with them, so they still point at the old rows: ${shown}${more}. Check them in Excel.`;
}
