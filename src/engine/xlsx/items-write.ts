/**
 * Writing what a workbook holds besides its cells: defined names, how each
 * sheet is hidden, notes, data validation and conditional formats. One pass
 * over the file a writer made, whichever writer it was: it reads the items
 * back and rewrites only those that differ from the model, so the patch
 * writer's output keeps Main's bytes wherever Main's items stand, and the
 * rebuild writer's (ExcelJS, which drops or changes some of them) is put
 * right.
 *
 * Extended (x14) validation and conditional formats live in the sheet's
 * extension list in a form of their own: they are kept as the writer left
 * them, and a change to one that did not arrive is named in a notice.
 */
import type JSZip from 'jszip';
import { isInternalTarget } from '../common/relationships';
import type { Limits } from '../common/limits';
import {
  formOfRelationships,
  isRelationshipType,
  PACKAGE_RELATIONSHIPS,
  relationshipType,
  RELATIONSHIPS,
  SHEET_MAIN,
  type Form,
} from '../common/namespaces';
import { TextCount } from '../common/text-count';
import { escapeXml } from '../common/xml';
import { XmlText, type Splice } from '../common/xml-edit';
import { toA1 } from './a1';
import { addItems, workbookParts, type WorkbookParts } from './items-read';
import { mapItems, ownLayout, planLayout, type MappedItems } from './items-map';
import { folderOf, parseRelationships, relsPathFor, resolveTarget } from './package';
import { readWorkbook } from './parse';
import type { MergePlan } from './plan';
import {
  splitCellKey,
  type DefinedNameModel,
  type RangeItem,
  type SheetModel,
  type WorkbookModel,
} from './types';
import { encodeOoxmlText } from './ooxml-text';

const COMMENTS_CONTENT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';
const VML_CONTENT = 'application/vnd.openxmlformats-officedocument.vmlDrawing';

/** The worksheet elements that come after conditional formats, in the schema's order. */
const AFTER_FORMATS = [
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
const AFTER_VALIDATIONS = AFTER_FORMATS.slice(1);
const AFTER_LEGACY_DRAWING = AFTER_FORMATS.slice(AFTER_FORMATS.indexOf('legacyDrawingHF'));

/** The workbook elements definedNames follows, nearest last. */
const BEFORE_NAMES = ['sheets', 'functionGroups', 'externalReferences'];

/** An item that lives in the extension list (x14), which this pass leaves as written. */
const isExtended = (item: RangeItem): boolean => /^<x14[\w-]*:/.test(item.xml);

const ruleKey = (items: RangeItem[]): string =>
  items.map((item) => `${item.ref}\u0000${item.sig}`).join('\u0001');

/** "x:" from "<x:worksheet ...", "" when unprefixed. */
const prefixOf = (xml: string, local: string): string =>
  new RegExp(`<([\\w.-]+:)?${local}[\\s/>]`).exec(xml)?.[1] ?? '';

/** The XML with its root's prefix (and every tag sharing it) changed to `to`. */
function retag(xml: string, to: string): string {
  const from = /^<([\w.-]+:)?/.exec(xml)?.[1] ?? '';
  if (from === to) return xml;
  return xml.replace(
    /<(\/?)([\w.-]+:)?([A-Za-z][\w.-]*)/g,
    (whole, slash: string, prefix: string | undefined, local: string) =>
      (prefix ?? '') === from ? `<${slash}${to}${local}` : whole,
  );
}

/** The item's element, written over its range. */
const withRef = (xml: string, ref: string): string =>
  xml.replace(/^(<[\w.:-]+)/, `$1 sqref="${escapeXml(ref)}"`);

async function partText(zip: JSZip, path: string): Promise<string | undefined> {
  return zip.file(path)?.async('string');
}

/** The items a file holds, read back as the reader reads them. */
function itemsOf(model: WorkbookModel, pkg: ReturnType<typeof readWorkbook>, limits: Limits) {
  const read: WorkbookModel = {
    sheets: model.sheets.map((sheet): SheetModel => ({
      name: sheet.name,
      rowCount: 0,
      colCount: 0,
      cells: {},
    })),
  };
  addItems(read, pkg, limits, new TextCount(limits));
  return read;
}

/** A sheet's items for comparing: what this pass writes, and the extended rules it does not. */
function sheetItems(sheet: SheetModel | undefined) {
  const validations = sheet?.validations ?? [];
  const formats = sheet?.conditionalFormats ?? [];
  return {
    validations: validations.filter((item) => !isExtended(item)),
    formats: formats.filter((item) => !isExtended(item)),
    extended: ruleKey([...validations, ...formats].filter(isExtended)),
    notes: JSON.stringify(Object.entries(sheet?.notes ?? {}).toSorted()),
    state: sheet?.state,
  };
}

const namesKey = (names: DefinedNameModel[] | undefined): string =>
  JSON.stringify(
    (names ?? []).map((name) => [name.name, name.scope ?? '', name.formula, !!name.hidden]),
  );

/** One line per item, for telling whether two mapped versions hold the same items. */
function mappedKey(items: MappedItems): string {
  const lines: string[] = [];
  for (const [key, name] of items.names) lines.push(`n ${key} ${name.text}`);
  for (const [key, note] of items.notes) lines.push(`o ${key} ${note.text}`);
  for (const [key, rule] of items.validations) lines.push(`v ${key} ${rule.ref} ${rule.item.sig}`);
  for (const [key, rule] of items.conditionalFormats)
    lines.push(`f ${key} ${rule.ref} ${rule.item.sig}`);
  for (const [sheet, state] of items.states) lines.push(`s ${sheet} ${state}`);
  return lines.toSorted().join('\n');
}

/**
 * Whether the patch writer, which edits Main's package and shifts its stored
 * addresses as rows move, already wrote the model's items: Main's items, in
 * the result's layout, are the model's.
 */
export function patchKeepsItems(
  model: WorkbookModel,
  plan: MergePlan,
  mainModel: WorkbookModel,
): boolean {
  return (
    mappedKey(mapItems(mainModel, planLayout(plan, mainModel, 'main'))) ===
    mappedKey(mapItems(model, ownLayout(model)))
  );
}

/** The written file with the model's items; notices name what it could not write. */
export async function writeItems(
  buffer: Buffer,
  model: WorkbookModel,
  limits: Limits,
): Promise<{ buffer: Buffer; notices: string[] }> {
  const pkg = readWorkbook(buffer, limits);
  const parts = workbookParts(pkg, limits);
  if (!parts) return { buffer, notices: [] };
  const written = itemsOf(model, pkg, limits);
  const zip = pkg.jszip();
  const notices: string[] = [];
  let changed = false;

  const states = model.sheets.some((sheet, i) => sheet.state !== written.sheets[i]?.state);
  if (states || namesKey(model.names) !== namesKey(written.names)) {
    await writeWorkbookPart(zip, parts, model, limits);
    changed = true;
  }
  const styles = new Styles(zip, parts.styles, limits);
  for (const [i, sheet] of model.sheets.entries()) {
    const path = parts.sheets.get(sheet.name);
    if (!path) continue;
    const want = sheetItems(sheet);
    const have = sheetItems(written.sheets[i]);
    if (want.extended !== have.extended)
      notices.push(
        `Extended data validation or conditional formats on “${sheet.name}” were kept as written: a change to them did not reach the merged file.`,
      );
    const rules =
      ruleKey(want.validations) !== ruleKey(have.validations) ||
      ruleKey(want.formats) !== ruleKey(have.formats);
    if (rules) {
      await writeRules(zip, path, want.validations, want.formats, styles, limits);
      changed = true;
    }
    if (want.notes !== have.notes) {
      await new Notes(zip, path, limits).write(sheet.notes ?? {}, sheet.noteAuthors ?? {});
      changed = true;
    }
  }
  await styles.save();
  return { buffer: changed ? await pkg.write(zip) : buffer, notices };
}

// ---------------------------------------------------------------------------
// The workbook part: names and sheet states

async function writeWorkbookPart(
  zip: JSZip,
  parts: WorkbookParts,
  model: WorkbookModel,
  limits: Limits,
): Promise<void> {
  const xml = (await partText(zip, parts.workbook)) ?? '';
  const part = new XmlText(
    xml,
    [
      '*:workbook',
      '*:bookViews',
      '*:workbookView',
      '*:sheets',
      '*:sheet',
      '*:functionGroups',
      '*:externalReferences',
      '*:definedNames',
    ],
    limits.depth,
  );
  const prefix = prefixOf(xml, 'workbook');
  const splices: Splice[] = [];
  const order: string[] = [];
  const hidden = new Set<number>();
  for (const element of part.named('*:sheet')) {
    const name = part.attribute(element, 'name') ?? '';
    const index = order.length;
    order.push(name);
    const state = model.sheets.find((sheet) => sheet.name === name)?.state ?? null;
    if (state) hidden.add(index);
    if ((part.attribute(element, 'state') ?? null) !== state)
      splices.push(part.setAttribute(element, 'state', state));
  }
  // the tab shown first must be visible
  const firstVisible = order.findIndex((_, i) => !hidden.has(i));
  for (const view of part.named('*:workbookView')) {
    const at = Number(part.attribute(view, 'activeTab') ?? '0');
    if (hidden.has(at) && firstVisible >= 0)
      splices.push(part.setAttribute(view, 'activeTab', String(firstVisible)));
  }
  const names = (model.names ?? []).flatMap((name) => {
    const scope = name.scope === undefined ? -1 : order.indexOf(name.scope);
    if (name.scope !== undefined && scope < 0) return [];
    const attributes =
      `name="${escapeXml(name.name)}"` +
      (scope >= 0 ? ` localSheetId="${scope}"` : '') +
      (name.hidden ? ' hidden="1"' : '');
    return [
      `<${prefix}definedName ${attributes}>${escapeXml(name.formula)}</${prefix}definedName>`,
    ];
  });
  const list = names.length
    ? `<${prefix}definedNames>${names.join('')}</${prefix}definedNames>`
    : '';
  const existing = part.named('*:definedNames')[0];
  if (existing) splices.push({ from: existing.start, to: existing.end, text: list });
  else if (list) {
    const after = BEFORE_NAMES.flatMap((name) => part.named(`*:${name}`)).at(-1);
    const at = after ? after.end : (part.named('*:workbook')[0]?.openEnd ?? 0);
    splices.push({ from: at, to: at, text: list });
  }
  zip.file(parts.workbook, part.spliced(splices));
}

// ---------------------------------------------------------------------------
// The styles part: formats of conditional formats

class Styles {
  private xml: string | undefined;
  private formats: string[] = [];
  private added: string[] = [];
  private loaded = false;

  constructor(
    private readonly zip: JSZip,
    private readonly path: string | undefined,
    private readonly limits: Limits,
  ) {}

  private async load(): Promise<void> {
    if (this.loaded) return;
    this.loaded = true;
    this.xml = this.path ? await partText(this.zip, this.path) : undefined;
    if (!this.xml) return;
    const part = new XmlText(this.xml, ['*:styleSheet', '*:dxfs', '*:dxf'], this.limits.depth);
    const list = part.named('*:dxfs').find((element) => element.level === 2);
    this.formats = list
      ? list.children.filter((child) => part.matches(child, '*:dxf')).map((dxf) => part.outer(dxf))
      : [];
  }

  /** The index of a format, added to the styles part when it is not there. */
  async indexOf(dxf: string): Promise<number> {
    await this.load();
    const own = retag(dxf, prefixOf(this.xml ?? '', 'styleSheet'));
    const all = [...this.formats, ...this.added];
    const found = all.indexOf(own);
    if (found >= 0) return found;
    this.added.push(own);
    return all.length;
  }

  async save(): Promise<void> {
    if (!this.added.length || !this.xml || !this.path) return;
    const part = new XmlText(
      this.xml,
      ['*:styleSheet', '*:dxfs', '*:tableStyles', '*:colors', '*:extLst'],
      this.limits.depth,
    );
    const prefix = prefixOf(this.xml, 'styleSheet');
    const count = String(this.formats.length + this.added.length);
    const list = part.named('*:dxfs').find((element) => element.level === 2);
    const splices: Splice[] = [];
    if (list && !list.empty) {
      splices.push({ from: list.closeStart, to: list.closeStart, text: this.added.join('') });
      splices.push(part.setAttribute(list, 'count', count));
    } else {
      const whole = `<${prefix}dxfs count="${count}">${this.added.join('')}</${prefix}dxfs>`;
      if (list) splices.push({ from: list.start, to: list.end, text: whole });
      else {
        const root = part.named('*:styleSheet')[0];
        const before = ['*:tableStyles', '*:colors', '*:extLst']
          .flatMap((name) => part.named(name).filter((element) => element.parent === root))
          .toSorted((a, b) => a.start - b.start)[0];
        const at = before ? before.start : (root?.closeStart ?? this.xml.length);
        splices.push({ from: at, to: at, text: whole });
      }
    }
    this.zip.file(this.path, part.spliced(splices));
  }
}

// ---------------------------------------------------------------------------
// A sheet's rules

/** Where a sheet's cells end, and its closing tag starts: the part in between holds its items. */
function tailBounds(xml: string): { after: number; end: number } | undefined {
  const close = xml.lastIndexOf('sheetData>');
  const empty = xml.lastIndexOf('sheetData/>');
  const after = Math.max(
    close >= 0 ? close + 'sheetData>'.length : -1,
    empty >= 0 ? empty + 'sheetData/>'.length : -1,
  );
  const end = xml.lastIndexOf('</');
  return after < 0 || end < after ? undefined : { after, end };
}

const TAIL_ELEMENTS = [
  'tail',
  '*:conditionalFormatting',
  '*:dataValidations',
  ...AFTER_FORMATS.map((name) => `*:${name}`),
];

/** The tail's top-level elements, the scanner over it, and a way to splice it back into the sheet. */
function sheetTail(xml: string, limits: Limits) {
  const bounds = tailBounds(xml);
  if (!bounds) return undefined;
  const wrapped = `<tail>${xml.slice(bounds.after, bounds.end)}</tail>`;
  const part = new XmlText(wrapped, TAIL_ELEMENTS, limits.depth);
  const top = part.elements.filter((element) => element.level === 2);
  const write = (splices: Splice[]): string => {
    const inner = part.spliced(splices);
    return (
      xml.slice(0, bounds.after) +
      inner.slice('<tail>'.length, -'</tail>'.length) +
      xml.slice(bounds.end)
    );
  };
  /** Where to put an element that comes before every one of `following`. */
  const before = (following: string[]): number => {
    const next = top.find((element) =>
      following.some((name) => part.matches(element, `*:${name}`)),
    );
    return next ? next.start : wrapped.length - '</tail>'.length;
  };
  return { part, top, write, before };
}

async function writeRules(
  zip: JSZip,
  path: string,
  validations: RangeItem[],
  formats: RangeItem[],
  styles: Styles,
  limits: Limits,
): Promise<void> {
  const xml = (await partText(zip, path)) ?? '';
  const tail = sheetTail(xml, limits);
  if (!tail) return;
  const { part, top } = tail;
  const prefix = prefixOf(xml, 'worksheet');
  const splices: Splice[] = [];

  // conditional formats: every main one replaced, in the model's order, where the first stood
  const oldFormats = top.filter((element) => part.matches(element, '*:conditionalFormatting'));
  const written: string[] = [];
  let priority = 0;
  for (const item of formats) {
    let rule = retag(item.xml, prefix);
    const dxfs = item.dxfs ?? [];
    let next = 0;
    const indices: number[] = [];
    for (const dxf of dxfs) indices.push(await styles.indexOf(dxf || '<dxf/>'));
    rule = rule.replace(/\bdxfId\s*=\s*"[^"]*"/g, (whole) =>
      next < indices.length ? `dxfId="${indices[next++]}"` : whole,
    );
    // priorities in the order written: rules from two versions may share one
    rule = rule.replace(/\bpriority\s*=\s*"[^"]*"/g, () => `priority="${++priority}"`);
    written.push(withRef(rule, item.ref));
  }
  const formatsAt = oldFormats[0]?.start ?? tail.before(AFTER_FORMATS);
  for (const element of oldFormats)
    splices.push({ from: element.start, to: element.end, text: '' });
  splices.push({ from: formatsAt, to: formatsAt, text: written.join('') });

  // validation: the list replaced, or put where the schema has it
  const oldList = top.find((element) => part.matches(element, '*:dataValidations'));
  const list = validations.length
    ? `<${prefix}dataValidations count="${validations.length}">${validations
        .map((item) => withRef(retag(item.xml, prefix), item.ref))
        .join('')}</${prefix}dataValidations>`
    : '';
  if (oldList) splices.push({ from: oldList.start, to: oldList.end, text: list });
  else if (list) {
    const at = tail.before(AFTER_VALIDATIONS);
    splices.push({ from: at, to: at, text: list });
  }
  zip.file(path, tail.write(splices));
}

// ---------------------------------------------------------------------------
// A sheet's notes: its comments part and the VML that shows them

/** The relationships of a part, with the means to add one. */
class Rels {
  private xml: string | undefined;

  constructor(
    private readonly zip: JSZip,
    private readonly part: string,
    private readonly limits: Limits,
  ) {}

  async load(): Promise<Array<{ id: string; type?: string; target: string; path: string }>> {
    this.xml = await partText(this.zip, relsPathFor(this.part));
    return (this.xml ? parseRelationships(this.xml, this.limits.depth) : [])
      .filter((rel) => isInternalTarget(rel.mode))
      .map((rel) => ({ ...rel, path: resolveTarget(folderOf(this.part), rel.target) }));
  }

  /** Adds a relationship to the part at `path`; returns its id. */
  async add(type: string, path: string): Promise<string> {
    const existing = await this.load();
    let n = existing.length + 1;
    while (existing.some((rel) => rel.id === `rIdCs${n}`)) n++;
    const id = `rIdCs${n}`;
    const rel = `<Relationship Id="${id}" Type="${type}" Target="${escapeXml(relativeTo(folderOf(this.part), path))}"/>`;
    const xml =
      this.xml && this.xml.includes('</Relationships>')
        ? this.xml.replace(/<\/Relationships>\s*$/, `${rel}</Relationships>`)
        : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${PACKAGE_RELATIONSHIPS}">${rel}</Relationships>`;
    this.zip.file(relsPathFor(this.part), xml);
    this.xml = xml;
    return id;
  }
}

/** The target of a relationship from a part in `folder` to the part at `path`, as Excel writes it. */
function relativeTo(folder: string, path: string): string {
  const from = folder.split('/').filter(Boolean);
  const to = path.split('/');
  let same = 0;
  while (same < from.length && same < to.length - 1 && from[same] === to[same]) same++;
  return [...from.slice(same).map(() => '..'), ...to.slice(same)].join('/');
}

/** A part name not in the package: `xl/comments3.xml` from `xl/comments`, `.xml`. */
function freeName(zip: JSZip, stem: string, extension: string): string {
  const taken = new Set(Object.keys(zip.files).map((name) => name.toLowerCase()));
  let n = 1;
  while (taken.has(`${stem}${n}${extension}`.toLowerCase())) n++;
  return `${stem}${n}${extension}`;
}

async function addContentType(zip: JSZip, path: string, type: string, extension?: string) {
  const xml = (await partText(zip, '[Content_Types].xml')) ?? '';
  let entry: string;
  if (extension) {
    if (new RegExp(`Extension="${extension}"`, 'i').test(xml)) return;
    entry = `<Default Extension="${extension}" ContentType="${type}"/>`;
  } else entry = `<Override PartName="/${escapeXml(path)}" ContentType="${type}"/>`;
  zip.file('[Content_Types].xml', xml.replace(/<\/Types>\s*$/, `${entry}</Types>`));
}

const VML_HEAD =
  '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">';
const NOTE_SHAPE_TYPE =
  '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>';
const SHAPE = /<v:shape\b[\s\S]*?<\/v:shape>/g;

/** The VML box that shows a note at (r, c), as Excel writes one. */
function noteShape(id: number, r: number, c: number): string {
  return `<v:shape id="_x0000_s${id}" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:${id};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${c}, 15, ${Math.max(0, r - 2)}, 10, ${c + 2}, 15, ${r + 2}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${r - 1}</x:Row><x:Column>${c - 1}</x:Column></x:ClientData></v:shape>`;
}

/** Where a note shape is: "r:c", or undefined for a shape that is not a note. */
function shapeCell(shape: string): string | undefined {
  if (!/ObjectType\s*=\s*"Note"/.test(shape)) return undefined;
  const row = /<x:Row>\s*(\d+)/.exec(shape)?.[1];
  const col = /<x:Column>\s*(\d+)/.exec(shape)?.[1];
  return row === undefined || col === undefined
    ? undefined
    : `${Number(row) + 1}:${Number(col) + 1}`;
}

class Notes {
  constructor(
    private readonly zip: JSZip,
    private readonly sheetPath: string,
    private readonly limits: Limits,
  ) {}

  async write(notes: Record<string, string>, authors: Record<string, string> = {}): Promise<void> {
    const rels = new Rels(this.zip, this.sheetPath, this.limits);
    const existing = await rels.load();
    // a Strict workbook's parts are written in its own form (the fifteenth review, must 2)
    const form = formOfRelationships(await partText(this.zip, '_rels/.rels'));
    let commentsPath = existing.find((rel) => isRelationshipType(rel.type, 'comments'))?.path;
    let vmlPath = existing.find((rel) => isRelationshipType(rel.type, 'vmlDrawing'))?.path;
    const keys = Object.keys(notes).toSorted((a, b) => {
      const x = splitCellKey(a);
      const y = splitCellKey(b);
      return x.r - y.r || x.c - y.c;
    });
    if (!commentsPath) {
      if (!keys.length) return;
      commentsPath = freeName(this.zip, 'xl/comments', '.xml');
      await rels.add(relationshipType(form, 'comments'), commentsPath);
      await addContentType(this.zip, commentsPath, COMMENTS_CONTENT);
    }
    if (!vmlPath) {
      vmlPath = freeName(this.zip, 'xl/drawings/vmlDrawing', '.vml');
      const id = await rels.add(relationshipType(form, 'vmlDrawing'), vmlPath);
      await addContentType(this.zip, vmlPath, VML_CONTENT, 'vml');
      await this.addLegacyDrawing(id, form);
    }
    await this.writeComments(commentsPath, notes, keys, authors, form);
    await this.writeShapes(vmlPath, keys);
  }

  private async writeComments(
    path: string,
    notes: Record<string, string>,
    keys: string[],
    authors: Record<string, string>,
    form: Form,
  ) {
    const xml =
      (await partText(this.zip, path)) ??
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns="${SHEET_MAIN[form]}"><authors><author></author></authors><commentList></commentList></comments>`;
    const part = new XmlText(
      xml,
      ['*:comments', '*:authors', '*:author', '*:commentList', '*:comment', '*:t'],
      this.limits.depth,
    );
    const prefix = prefixOf(xml, 'comments');
    // a note whose text stands keeps its element, and the formatting in it
    const kept = new Map<string, string>();
    for (const comment of part.named('*:comment')) {
      const ref = part.attribute(comment, 'ref');
      if (!ref) continue;
      const text = comment.children
        .filter((child) => part.matches(child, '*:t'))
        .map((t) => part.textOf(t) ?? '')
        .join('');
      kept.set(`${ref.replace(/:.*/, '')}\u0000${text}`, part.outer(comment));
    }
    // the authors the part names, and those the new notes add after them
    const names = part.named('*:author').map((author) => part.textOf(author) ?? '');
    if (!names.length) names.push('');
    const named = names.length;
    const authorId = (key: string): number => {
      const author = authors[key];
      if (!author) return 0;
      const at = names.indexOf(author);
      if (at >= 0) return at;
      names.push(author);
      return names.length - 1;
    };
    const elements = keys.map((key) => {
      const { r, c } = splitCellKey(key);
      const ref = toA1(r, c);
      return (
        kept.get(`${ref}\u0000${notes[key]}`) ??
        `<${prefix}comment ref="${ref}" authorId="${authorId(key)}"><${prefix}text><${prefix}r><${prefix}t xml:space="preserve">${escapeXml(encodeOoxmlText(notes[key]))}</${prefix}t></${prefix}r></${prefix}text></${prefix}comment>`
      );
    });
    const splices: Splice[] = [];
    const list0 = part.named('*:authors')[0];
    const root = part.named('*:comments')[0];
    const authorsXml = `<${prefix}authors>${names.map((name) => `<${prefix}author>${escapeXml(name)}</${prefix}author>`).join('')}</${prefix}authors>`;
    const hasAuthor = !!list0 && list0.children.some((child) => part.matches(child, '*:author'));
    // a new note names an author: the list holds one at least, and each a note brings
    if (!list0 && root) splices.push({ from: root.openEnd, to: root.openEnd, text: authorsXml });
    else if (list0 && (!hasAuthor || names.length > named))
      splices.push({ from: list0.start, to: list0.end, text: authorsXml });
    const list = part.named('*:commentList')[0];
    const listXml = `<${prefix}commentList>${elements.join('')}</${prefix}commentList>`;
    if (list) splices.push({ from: list.start, to: list.end, text: listXml });
    else if (root) splices.push({ from: root.closeStart, to: root.closeStart, text: listXml });
    this.zip.file(path, part.spliced(splices));
  }

  private async writeShapes(path: string, keys: string[]) {
    let vml = (await partText(this.zip, path)) ?? '';
    if (!vml.includes('</xml>')) {
      // a drawing of its own: shape ids in a block no other drawing of the workbook uses
      const used = await Promise.all(
        Object.keys(this.zip.files)
          .filter((name) => /\.vml$/i.test(name) && name !== path)
          .map(async (name) => (await partText(this.zip, name)) ?? ''),
      );
      const blocks = used.flatMap((text) =>
        [...text.matchAll(/data\s*=\s*"([\d,\s]+)"/g)].flatMap((m) => m[1].split(',').map(Number)),
      );
      const block = Math.max(0, ...blocks) + 1;
      vml = `${VML_HEAD}<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${block}"/></o:shapelayout>${NOTE_SHAPE_TYPE}</xml>`;
    }
    const wanted = new Set(keys);
    const present = new Set<string>();
    vml = vml.replace(SHAPE, (shape) => {
      const cell = shapeCell(shape);
      if (cell === undefined) return shape;
      if (!wanted.has(cell) || present.has(cell)) return '';
      present.add(cell);
      return shape;
    });
    if (!/id\s*=\s*"_x0000_t202"/.test(vml))
      vml = vml.replace(/<\/xml>\s*$/, `${NOTE_SHAPE_TYPE}</xml>`);
    const ids = [...vml.matchAll(/_x0000_s(\d+)/g)].map((m) => Number(m[1]));
    const block = Number(/data\s*=\s*"(\d+)/.exec(vml)?.[1] ?? '1');
    let id = Math.max(block * 1024, ...ids);
    const added = keys
      .filter((key) => !present.has(key))
      .map((key) => {
        const { r, c } = splitCellKey(key);
        return noteShape(++id, r, c);
      });
    vml = vml.replace(/<\/xml>\s*$/, `${added.join('')}</xml>`);
    this.zip.file(path, vml);
  }

  private async addLegacyDrawing(id: string, form: Form): Promise<void> {
    const xml = (await partText(this.zip, this.sheetPath)) ?? '';
    const tail = sheetTail(xml, this.limits);
    if (!tail) return;
    const prefix = prefixOf(xml, 'worksheet');
    const at = tail.before(AFTER_LEGACY_DRAWING);
    const element = `<${prefix}legacyDrawing xmlns:r="${RELATIONSHIPS[form]}" r:id="${id}"/>`;
    this.zip.file(this.sheetPath, tail.write([{ from: at, to: at, text: element }]));
  }
}
