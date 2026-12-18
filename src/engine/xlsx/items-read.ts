/**
 * Reading what a workbook holds besides its cells: defined names, how each
 * sheet is hidden, cell notes, data validation and conditional formats. Read
 * from the XML through the engine's scanner, not from ExcelJS, which drops
 * names that are formulas, loses validation formulas and expands a rule over
 * a range into one per cell. A sheet's rules come after its cells, so only
 * the part of the sheet after </sheetData> is scanned.
 */
import { isRelationshipType } from '../common/namespaces';
import { isInternalTarget } from '../common/relationships';
import { createHash } from 'node:crypto';
import type { Package } from '../common/archive';
import type { Limits } from '../common/limits';
import type { TextCount } from '../common/text-count';
import { XmlText, type XmlElement } from '../common/xml-edit';
import { parseA1 } from './a1';
import {
  folderOf,
  parseRelationships,
  relsPathFor,
  resolveTarget,
  type Relationship,
} from './package';
import {
  cellKey,
  type DefinedNameModel,
  type RangeItem,
  type SheetModel,
  type WorkbookModel,
} from './types';
import { decodeOoxmlText } from './ooxml-text';

/** The parts of a workbook the items are read from. */
export interface WorkbookParts {
  workbook: string;
  /** sheet name -> its part */
  sheets: Map<string, string>;
  styles?: string;
}

const STATES = new Set(['hidden', 'veryHidden']);

function relationships(pkg: Package, part: string, limits: Limits): Relationship[] {
  const text = pkg.text(relsPathFor(part));
  return text ? parseRelationships(text, limits.depth) : [];
}

const relId = (attributes: Record<string, string>): string | undefined =>
  attributes['r:id'] ?? Object.entries(attributes).find(([name]) => name.endsWith(':id'))?.[1];

/** Where the workbook, its sheets and its styles are; undefined when the package has no workbook. */
export function workbookParts(pkg: Package, limits: Limits): WorkbookParts | undefined {
  const root = parseRelationships(pkg.text('_rels/.rels') ?? '', limits.depth).find((rel) =>
    isRelationshipType(rel.type, 'officeDocument'),
  );
  if (!root) return undefined;
  // each part as the package names it, whatever case the relationships spell it in
  const workbook = pkg.nameOf(resolveTarget('', root.target));
  const xml = pkg.text(workbook);
  if (!xml) return undefined;
  const rels = relationships(pkg, workbook, limits);
  const text = new XmlText(xml, ['*:workbook', '*:sheets', '*:sheet'], limits.depth);
  const sheets = new Map<string, string>();
  for (const sheet of text.named('*:sheet')) {
    const attributes = text.attributes(sheet);
    const rel = rels.find((candidate) => candidate.id === relId(attributes));
    if (rel && attributes.name !== undefined)
      sheets.set(attributes.name, pkg.nameOf(resolveTarget(folderOf(workbook), rel.target)));
  }
  const styles = rels.find((rel) => rel.type?.endsWith('/styles'));
  return {
    workbook,
    sheets,
    styles: styles ? pkg.nameOf(resolveTarget(folderOf(workbook), styles.target)) : undefined,
  };
}

/** The workbook's defined names, and each sheet's state, from the workbook part. */
function readWorkbookPart(
  xml: string,
  limits: Limits,
  text: TextCount,
): {
  names: DefinedNameModel[];
  states: Map<string, string | undefined>;
  date1904: boolean;
  recalcOnOpen: boolean;
  precisionAsDisplayed: boolean;
} {
  const part = new XmlText(
    xml,
    [
      '*:workbook',
      '*:workbookPr',
      '*:calcPr',
      '*:sheets',
      '*:sheet',
      '*:definedNames',
      '*:definedName',
    ],
    limits.depth,
  );
  const order: string[] = [];
  const states = new Map<string, string | undefined>();
  for (const sheet of part.named('*:sheet')) {
    const { name, state } = part.attributes(sheet);
    if (name === undefined) continue;
    order.push(name);
    states.set(name, state);
  }
  const names: DefinedNameModel[] = [];
  for (const element of part.named('*:definedName')) {
    const attributes = part.attributes(element);
    const formula = (part.textOf(element) ?? '').replace(/^=/, '');
    if (!attributes.name) continue;
    const scopeIndex =
      attributes.localSheetId === undefined ? undefined : Number(attributes.localSheetId);
    const name: DefinedNameModel = { name: attributes.name, formula };
    if (scopeIndex !== undefined && order[scopeIndex] !== undefined) name.scope = order[scopeIndex];
    if (attributes.hidden === '1' || attributes.hidden === 'true') name.hidden = true;
    text.add(name.name);
    text.add(formula);
    names.push(name);
  }
  const properties = part.named('*:workbookPr')[0];
  const date1904 = /^(1|true)$/.test((properties && part.attribute(properties, 'date1904')) ?? '');
  const calculation = part.named('*:calcPr')[0];
  const recalcOnOpen = /^(1|true)$/.test(
    (calculation && part.attribute(calculation, 'fullCalcOnLoad')) ?? '',
  );
  const precisionAsDisplayed = /^(0|false)$/.test(
    (calculation && part.attribute(calculation, 'fullPrecision')) ?? '',
  );
  return { names, states, date1904, recalcOnOpen, precisionAsDisplayed };
}

/** The `<dxf>` formats of the styles part, as written. */
function readFormats(pkg: Package, styles: string | undefined, limits: Limits): string[] {
  const xml = styles ? pkg.text(styles) : undefined;
  if (!xml) return [];
  const part = new XmlText(xml, ['*:styleSheet', '*:dxfs', '*:dxf'], limits.depth);
  return part.named('*:dxf').map((dxf) => part.outer(dxf));
}

const UTF8 = new TextDecoder();

/**
 * The XML after a sheet's cells, as an element of its own so the scanner can
 * read it: everything between </sheetData> (or <sheetData/>) and the closing
 * tag of the worksheet.
 */
export function sheetTail(bytes: Buffer): string | undefined {
  const close = bytes.lastIndexOf('sheetData>');
  const empty = bytes.lastIndexOf('sheetData/>');
  const after = Math.max(
    close >= 0 ? close + 'sheetData>'.length : -1,
    empty >= 0 ? empty + 'sheetData/>'.length : -1,
  );
  const end = bytes.lastIndexOf('</');
  if (after < 0 || end < after) return undefined;
  return `<tail>${UTF8.decode(bytes.subarray(after, end))}</tail>`;
}

const TAIL_NAMES = [
  'tail',
  '*:conditionalFormatting',
  '*:cfRule',
  '*:formula',
  '*:dataValidations',
  '*:dataValidation',
  '*:formula1',
  '*:formula2',
  '*:f',
  '*:sqref',
  '*:extLst',
  '*:ext',
  '*:dxf',
];

const TYPES: Record<string, string> = {
  whole: 'Whole number',
  decimal: 'Decimal',
  date: 'Date',
  time: 'Time',
  textLength: 'Text length',
};

const OPERATORS: Record<string, string> = {
  between: 'between',
  notBetween: 'not between',
  equal: 'equal to',
  notEqual: 'not equal to',
  greaterThan: 'greater than',
  lessThan: 'less than',
  greaterThanOrEqual: 'greater than or equal to',
  lessThanOrEqual: 'less than or equal to',
  containsText: 'containing',
  notContains: 'not containing',
  beginsWith: 'beginning with',
  endsWith: 'ending with',
};

/** A rule's sig: its element as written (no range), a format's index and a rule's priority left out and its formats in full. */
export function ruleSig(xml: string, dxfs: string[] = []): string {
  const rule = xml
    .replace(/\bdxfId\s*=\s*"[^"]*"/g, 'dxfId=""')
    .replace(/\bpriority\s*=\s*"[^"]*"/g, '');
  return hash(dxfs.length ? `${rule}|${dxfs.join('|')}` : rule);
}

function hash(text: string): string {
  return createHash('sha256').update(text).digest('base64url').slice(0, 22);
}

/** The formula texts of an element's formula children, in order (main or x14 spelling). */
function formulasOf(part: XmlText, element: XmlElement, names: string[]): string[] {
  const out: string[] = [];
  for (const child of element.children) {
    if (!names.some((name) => part.matches(child, name))) continue;
    const inner = child.children.find((grand) => part.matches(grand, '*:f'));
    out.push(part.textOf(inner ?? child) ?? '');
  }
  return out;
}

/** "Yes,No" from the list formula "\"Yes,No\"". */
const listText = (formula: string): string =>
  /^".*"$/.test(formula) ? formula.slice(1, -1).replace(/""/g, '"') : `=${formula}`;

function validationText(attributes: Record<string, string>, formulas: string[]): string {
  const type = attributes.type ?? 'none';
  const [first = '', second = ''] = formulas;
  let text: string;
  if (type === 'list') text = `List: ${listText(first)}`;
  else if (type === 'custom') text = `Custom formula: =${first}`;
  else if (type === 'none' || !TYPES[type]) text = 'Any value';
  else {
    const operator = attributes.operator ?? 'between';
    const bounds =
      operator === 'between' || operator === 'notBetween' ? `${first} and ${second}` : first;
    text = `${TYPES[type]} ${OPERATORS[operator] ?? operator} ${bounds}`;
  }
  const message = [attributes.promptTitle, attributes.prompt].filter(Boolean).join(': ');
  const error = [attributes.errorTitle, attributes.error].filter(Boolean).join(': ');
  if (message) text += `; message “${message}”`;
  if (error) text += `; error “${error}”`;
  return text;
}

/** The colour of a <color>-like attribute set, for a person. */
function colourOf(attributes: Record<string, string>): string | undefined {
  if (attributes.rgb) return `#${attributes.rgb.slice(-6)}`;
  if (attributes.theme !== undefined) return `theme colour ${attributes.theme}`;
  if (attributes.indexed !== undefined) return `colour ${attributes.indexed}`;
  return undefined;
}

/** "bold, text #006100, fill #C6EFCE" from a <dxf>. */
function formatText(dxf: string, limits: Limits): string {
  const part = new XmlText(
    dxf,
    [
      '*:dxf',
      '*:font',
      '*:b',
      '*:i',
      '*:u',
      '*:strike',
      '*:color',
      '*:fill',
      '*:patternFill',
      '*:bgColor',
      '*:fgColor',
      '*:numFmt',
      '*:border',
    ],
    limits.depth,
  );
  const out: string[] = [];
  const font = part.named('*:font')[0];
  if (font) {
    for (const [name, word] of [
      ['*:b', 'bold'],
      ['*:i', 'italic'],
      ['*:u', 'underlined'],
      ['*:strike', 'struck through'],
    ] as const) {
      const element = font.children.find((child) => part.matches(child, name));
      if (element && !/^(0|false)$/.test(part.attribute(element, 'val') ?? '')) out.push(word);
    }
    const colour = font.children.find((child) => part.matches(child, '*:color'));
    const text = colour ? colourOf(part.attributes(colour)) : undefined;
    if (text) out.push(`text ${text}`);
  }
  const fill = part.named('*:bgColor')[0] ?? part.named('*:fgColor')[0];
  const fillText = fill ? colourOf(part.attributes(fill)) : undefined;
  if (fillText) out.push(`fill ${fillText}`);
  const numFmt = part.named('*:numFmt')[0];
  if (numFmt) out.push(`number format ${part.attribute(numFmt, 'formatCode') ?? ''}`);
  if (part.named('*:border').length) out.push('border');
  return out.join(', ');
}

function ruleText(attributes: Record<string, string>, formulas: string[], format: string): string {
  const type = attributes.type ?? '';
  let text: string;
  switch (type) {
    case 'cellIs': {
      const operator = attributes.operator ?? 'equal';
      const bounds =
        operator === 'between' || operator === 'notBetween'
          ? formulas.join(' and ')
          : (formulas[0] ?? '');
      text = `Cell value ${OPERATORS[operator] ?? operator} ${bounds}`;
      break;
    }
    case 'expression':
      text = `Formula =${formulas[0] ?? ''}`;
      break;
    case 'containsText':
    case 'notContainsText':
    case 'beginsWith':
    case 'endsWith':
      text = `Text ${OPERATORS[attributes.operator ?? ''] ?? type} “${attributes.text ?? ''}”`;
      break;
    case 'top10':
      text = `${attributes.bottom === '1' ? 'Bottom' : 'Top'} ${attributes.rank ?? ''}${attributes.percent === '1' ? '%' : ''}`;
      break;
    case 'aboveAverage':
      text = attributes.aboveAverage === '0' ? 'Below average' : 'Above average';
      break;
    case 'colorScale':
      text = 'Colour scale';
      break;
    case 'dataBar':
      text = 'Data bar';
      break;
    case 'iconSet':
      text = 'Icon set';
      break;
    case 'duplicateValues':
      text = 'Duplicate values';
      break;
    case 'uniqueValues':
      text = 'Unique values';
      break;
    default:
      text = type ? type.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase() : 'Rule';
      text = text.charAt(0).toUpperCase() + text.slice(1);
  }
  return format ? `${text}: ${format}` : text;
}

/** An element's outer XML without its sqref attribute or xm:sqref child, and with each dxfId blanked. */
function withoutRange(part: XmlText, element: XmlElement): string {
  let xml = part.outer(element);
  const sqref = element.children.find((child) => part.matches(child, '*:sqref'));
  if (sqref) xml = xml.replace(part.outer(sqref), '');
  const start = part.slice(element.start, element.openEnd);
  const withoutAttribute = start.replace(/\s+sqref\s*=\s*("[^"]*"|'[^']*')/, '');
  return withoutAttribute + xml.slice(start.length);
}

/** The ref of a rule element: its sqref attribute, or its xm:sqref child (x14). */
function refOf(part: XmlText, element: XmlElement): string {
  const attribute = part.attribute(element, 'sqref');
  if (attribute !== undefined) return attribute.trim().replace(/\s+/g, ' ');
  const child = element.children.find((candidate) => part.matches(candidate, '*:sqref'));
  return (child ? (part.textOf(child) ?? '') : '').trim().replace(/\s+/g, ' ');
}

/** Whether an element is inside an extension list (x14 rules). */
function inExtension(element: XmlElement): boolean {
  for (let up = element.parent; up; up = up.parent) if (up.name.endsWith('ext')) return true;
  return false;
}

/** A sheet's data validation and conditional formats, from the XML after its cells. */
function readRules(
  tail: string,
  formats: string[],
  limits: Limits,
  text: TextCount,
): { validations: RangeItem[]; conditionalFormats: RangeItem[] } {
  const part = new XmlText(tail, TAIL_NAMES, limits.depth);
  const validations: RangeItem[] = [];
  const conditionalFormats: RangeItem[] = [];
  for (const element of part.named('*:dataValidation')) {
    const attributes = part.attributes(element);
    const formulas = formulasOf(part, element, ['*:formula1', '*:formula2']);
    const xml = withoutRange(part, element);
    const item: RangeItem = {
      ref: refOf(part, element),
      text: validationText(attributes, formulas),
      sig: ruleSig(xml),
      xml,
    };
    text.add(item.text);
    validations.push(item);
  }
  for (const element of part.named('*:conditionalFormatting')) {
    // an x14 rule's format is inside it; a main rule's is a dxfId into the styles part
    const rules = element.children.filter((child) => part.matches(child, '*:cfRule'));
    const dxfs: string[] = [];
    const texts = rules.map((rule) => {
      const attributes = part.attributes(rule);
      const index = attributes.dxfId === undefined ? undefined : Number(attributes.dxfId);
      const inline = rule.children.find((child) => part.matches(child, '*:dxf'));
      const dxf = inline ? part.outer(inline) : index === undefined ? undefined : formats[index];
      if (index !== undefined) dxfs.push(dxf ?? '');
      return ruleText(
        attributes,
        formulasOf(part, rule, ['*:formula', '*:f']),
        dxf ? formatText(dxf, limits) : '',
      );
    });
    const xml = withoutRange(part, element);
    const item: RangeItem = {
      ref: refOf(part, element),
      text: texts.join('; ') + (inExtension(element) ? ' (extended)' : ''),
      sig: ruleSig(xml, dxfs),
      xml,
    };
    if (dxfs.length) item.dxfs = dxfs;
    text.add(item.text);
    conditionalFormats.push(item);
  }
  return { validations, conditionalFormats };
}

/** A sheet's notes, from its comments part, by cell, and who wrote each where the part says. */
function readNotes(
  pkg: Package,
  sheetPart: string,
  limits: Limits,
  text: TextCount,
): { notes: Record<string, string>; authors: Record<string, string> } {
  const rel = relationships(pkg, sheetPart, limits).find(
    (candidate) => candidate.type?.endsWith('/comments') && isInternalTarget(candidate.mode),
  );
  const xml = rel ? pkg.text(resolveTarget(folderOf(sheetPart), rel.target)) : undefined;
  const notes: Record<string, string> = {};
  const authors: Record<string, string> = {};
  if (!xml) return { notes, authors };
  const part = new XmlText(
    xml,
    ['*:comments', '*:authors', '*:author', '*:commentList', '*:comment', '*:t'],
    limits.depth,
  );
  const names = part.named('*:author').map((author) => part.textOf(author) ?? '');
  for (const comment of part.named('*:comment')) {
    const ref = part.attribute(comment, 'ref');
    if (!ref) continue;
    const { r, c } = parseA1(ref.replace(/:.*/, ''));
    const joined = comment.children
      .filter((child) => part.matches(child, '*:t'))
      .map((t) => part.textOf(t) ?? '')
      .join('');
    const body = decodeOoxmlText(joined);
    text.add(body);
    notes[cellKey(r, c)] = body;
    const author = names[Number(part.attribute(comment, 'authorId') ?? 0)];
    if (author) authors[cellKey(r, c)] = author;
  }
  return { notes, authors };
}

/**
 * Adds to a model read by ExcelJS its defined names and each sheet's state,
 * notes, data validation and conditional formats, read from the package. A
 * sheet ExcelJS read but the workbook part does not list is left as it is.
 */
export function addItems(
  model: WorkbookModel,
  pkg: Package,
  limits: Limits,
  text: TextCount,
): void {
  const parts = workbookParts(pkg, limits);
  const workbookXml = parts ? pkg.text(parts.workbook) : undefined;
  if (!parts || !workbookXml) return;
  const { names, states, date1904, recalcOnOpen, precisionAsDisplayed } = readWorkbookPart(
    workbookXml,
    limits,
    text,
  );
  if (names.length) model.names = names;
  model.date1904 = date1904;
  if (recalcOnOpen) model.recalcOnOpen = true;
  model.precisionAsDisplayed = precisionAsDisplayed;
  const formats = readFormats(pkg, parts.styles, limits);
  for (const sheet of model.sheets) addSheetItems(sheet, pkg, parts, states, formats, limits, text);
}

function addSheetItems(
  sheet: SheetModel,
  pkg: Package,
  parts: WorkbookParts,
  states: Map<string, string | undefined>,
  formats: string[],
  limits: Limits,
  text: TextCount,
): void {
  const state = states.get(sheet.name);
  if (state && STATES.has(state)) sheet.state = state as SheetModel['state'];
  const part = parts.sheets.get(sheet.name);
  const bytes = part ? pkg.content(part) : undefined;
  if (!part || !bytes) return;
  const { notes, authors } = readNotes(pkg, part, limits, text);
  if (Object.keys(notes).length) sheet.notes = notes;
  if (Object.keys(authors).length) sheet.noteAuthors = authors;
  const tail = sheetTail(bytes);
  if (!tail) return;
  const { validations, conditionalFormats } = readRules(tail, formats, limits, text);
  if (validations.length) sheet.validations = validations;
  if (conditionalFormats.length) sheet.conditionalFormats = conditionalFormats;
}
