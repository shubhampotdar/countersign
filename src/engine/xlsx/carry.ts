/**
 * What Main's file holds that the rebuild writer (ExcelJS) does not model, or
 * models wrongly, but that can be carried across unchanged because nothing in
 * it points into the cells the rebuild rewrites:
 *
 * - workbook-level parts: the data connection list (xl/connections.xml) and
 *   custom XML parts (customXml/, where Power Query keeps its queries and
 *   add-ins keep their data), with their relationships and content types;
 * - the relationships of a part ExcelJS writes as it read it but without
 *   them (a theme whose fill is a picture), and what they point at;
 * - the tables of a sheet the rebuild kept in place, rows and columns
 *   unmoved, whose header cells still name their columns: ExcelJS's own
 *   round trip of a table can lose columns and its header row.
 *
 * Whatever else the rebuild drops is named (parts.ts), and the package
 * validator (common/validate.ts) holds the result in the tests.
 */
import { isRelationshipType } from '../common/namespaces';
import { isInternalTarget } from '../common/relationships';
import JSZip from 'jszip';
import type { Package } from '../common/archive';
import { must } from '../common/must';
import { attributesOf, escapeXml, unescapeXml } from '../common/xml';
import { parseRange } from './a1';
import { contentTypeOf } from './macros';
import { folderOf, parseRelationships, relsPathFor, resolveTarget } from './package';
import type { WorkbookModel } from './types';

const WRITTEN_WORKBOOK = 'xl/workbook.xml';
const CARRIED = /\/(connections|customXml)$/;
const CUSTOM_XML = /^customXml\//i;
/** The relationships in a relationships part's text; none when there is no part. */
const relsIn = (xml: string | undefined) => (xml ? parseRelationships(xml) : []);

const RELATIONSHIP_ID = /\sr:(?:id|embed|link|pict|href)="([^"]*)"/g;

/** Main's workbook part. */
function workbookOf(main: Package): string | undefined {
  const office = relsIn(main.text('_rels/.rels')).find((rel) =>
    isRelationshipType(rel.type, 'officeDocument'),
  );
  return office ? main.nameOf(resolveTarget('', office.target)) : undefined;
}

/** A part and every part its relationships reach inside the package. */
export function reach(main: Package, part: string, into: Set<string>): void {
  if (into.has(part) || !main.has(part)) return;
  into.add(part);
  const rels = main.content(relsPathFor(part))?.toString('utf8');
  if (!rels) return;
  for (const rel of parseRelationships(rels))
    if (isInternalTarget(rel.mode)) reach(main, resolveTarget(folderOf(part), rel.target), into);
}

/** The written package, as it is being put right. */
class Written {
  private changed = false;
  private readonly overrides: string[] = [];

  constructor(
    readonly zip: JSZip,
    private readonly main: Package,
    private types: string,
  ) {}

  async text(name: string): Promise<string | undefined> {
    return this.zip.file(name)?.async('string');
  }

  put(name: string, content: string | Buffer): void {
    this.zip.file(name, content);
    this.changed = true;
  }

  /** Copy a part of Main's, with its content type. */
  copy(part: string, as = part): void {
    this.put(as, must(this.main.content(part), 'a reached part is in the package'));
    const type = contentTypeOf(this.main.text('[Content_Types].xml') ?? '', part);
    if (type && contentTypeOf(this.types, as) !== type) {
      const override = `<Override PartName="/${escapeXml(as)}" ContentType="${escapeXml(type)}"/>`;
      this.overrides.push(override);
      this.types = this.types.replace('</Types>', `${override}</Types>`);
    }
  }

  /** What ExcelJS declares but does not write (a theme, when the workbook it read had none): undeclared. */
  async dropDangling(): Promise<void> {
    let types = this.types;
    for (const tag of types.match(/<Override\b[^>]*>/g) ?? []) {
      const part = (attributesOf(tag).PartName ?? '').replace(/^\//, '');
      if (!this.zip.file(part)) types = types.replace(tag, '');
    }
    if (types !== this.types) {
      this.types = types;
      this.zip.file('[Content_Types].xml', types);
      this.changed = true;
    }
    const rels = await this.text(relsPathFor(WRITTEN_WORKBOOK));
    if (!rels) return;
    let kept = rels;
    for (const tag of rels.match(/<Relationship\b[^>]*>/g) ?? []) {
      const a = attributesOf(tag);
      if (!isInternalTarget(a.TargetMode) || !a.Type?.endsWith('/theme')) continue;
      if (!this.zip.file(resolveTarget(folderOf(WRITTEN_WORKBOOK), a.Target ?? '')))
        kept = kept.replace(tag, '');
    }
    if (kept !== rels) this.put(relsPathFor(WRITTEN_WORKBOOK), kept);
  }

  async done(written: Buffer): Promise<Buffer> {
    if (!this.changed) return written;
    if (this.overrides.length) this.zip.file('[Content_Types].xml', this.types);
    return this.zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  }
}

/** Main's connections and custom XML. */
async function keepWorkbookParts(out: Written, main: Package, workbook: string): Promise<void> {
  const related = relsIn(main.text(relsPathFor(workbook))).filter(
    (rel) => CARRIED.test(rel.type) && isInternalTarget(rel.mode),
  );
  const orphans = main.names.filter((name) => CUSTOM_XML.test(name) && !name.includes('/_rels/'));
  if (!related.length && !orphans.length) return;
  const parts = new Set<string>();
  const carriedRels: string[] = [];
  const rels = must(
    await out.text(relsPathFor(WRITTEN_WORKBOOK)),
    'ExcelJS writes the workbook relationships',
  );
  const taken = new Set(parseRelationships(rels).map((rel) => rel.id));
  let n = 1;
  for (const rel of related) {
    const target = resolveTarget(folderOf(workbook), rel.target);
    if (out.zip.file(target)) continue;
    reach(main, target, parts);
    while (taken.has(`rIdKept${n}`)) n++;
    taken.add(`rIdKept${n}`);
    carriedRels.push(
      `<Relationship Id="rIdKept${n}" Type="${escapeXml(rel.type)}" Target="/${escapeXml(target)}"/>`,
    );
  }
  for (const orphan of orphans) if (!out.zip.file(orphan)) reach(main, orphan, parts);
  for (const part of parts) {
    out.copy(part);
    const partRels = main.content(relsPathFor(part));
    if (partRels) out.put(relsPathFor(part), partRels);
  }
  if (carriedRels.length)
    out.put(
      relsPathFor(WRITTEN_WORKBOOK),
      rels.replace('</Relationships>', `${carriedRels.join('')}</Relationships>`),
    );
}

/**
 * The relationships of a part ExcelJS wrote without them, though it uses
 * them, put back from Main's part of the same name with what they point at
 * (under a new name where the written file has another part of that name).
 */
async function keepPartRelationships(out: Written, main: Package): Promise<void> {
  const names = Object.keys(out.zip.files).filter(
    (name) => !name.endsWith('/') && !name.endsWith('.rels') && /\.xml$/i.test(name),
  );
  let n = 1;
  for (const name of names) {
    if (out.zip.file(relsPathFor(name)) || !main.has(relsPathFor(name))) continue;
    const xml = must(await out.text(name), 'a listed part');
    const used = new Set([...xml.matchAll(RELATIONSHIP_ID)].map((match) => match[1]));
    if (!used.size) continue;
    const rels = relsIn(main.content(relsPathFor(name))?.toString('utf8'));
    if (![...used].every((id) => rels.some((rel) => rel.id === id))) continue;
    const lines: string[] = [];
    for (const rel of rels) {
      if (!isInternalTarget(rel.mode)) {
        lines.push(
          `<Relationship Id="${escapeXml(rel.id)}" Type="${escapeXml(rel.type)}" Target="${escapeXml(rel.target)}" TargetMode="${escapeXml(rel.mode ?? 'External')}"/>`,
        );
        continue;
      }
      const target = resolveTarget(folderOf(name), rel.target);
      if (!main.has(target)) continue;
      let as = target;
      const existing = out.zip.file(target);
      if (existing) {
        const same = Buffer.from(await existing.async('uint8array')).equals(
          must(main.content(target), 'a part of Main'),
        );
        if (!same) {
          while (
            out.zip.file(
              `${folderOf(target)}/kept${n}_${target.slice(target.lastIndexOf('/') + 1)}`,
            )
          )
            n++;
          as = `${folderOf(target)}/kept${n}_${target.slice(target.lastIndexOf('/') + 1)}`;
          out.copy(target, as);
        }
      } else out.copy(target);
      lines.push(
        `<Relationship Id="${escapeXml(rel.id)}" Type="${escapeXml(rel.type)}" Target="/${escapeXml(as)}"/>`,
      );
    }
    out.put(
      relsPathFor(name),
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${lines.join('')}</Relationships>`,
    );
  }
}

/** Each sheet's table parts by display name, in a package read through `read`. */
async function tablesBySheet(
  read: (name: string) => Promise<string | undefined> | string | undefined,
  workbook: string,
): Promise<Map<string, Map<string, string>>> {
  const out = new Map<string, Map<string, string>>();
  const rels = relsIn(await read(relsPathFor(workbook)));
  for (const tag of (await read(workbook))?.match(/<(?:\w+:)?sheet\b[^>]*>/g) ?? []) {
    const a = attributesOf(tag);
    const id = Object.entries(a).find(([key]) => /(^|:)id$/.test(key))?.[1];
    const rel = rels.find((candidate) => candidate.id === id);
    if (!rel || a.name === undefined) continue;
    const sheet = resolveTarget(folderOf(workbook), rel.target);
    const tables = new Map<string, string>();
    for (const tableRel of relsIn(await read(relsPathFor(sheet))))
      if (tableRel.type.endsWith('/table') && isInternalTarget(tableRel.mode)) {
        const part = resolveTarget(folderOf(sheet), tableRel.target);
        const xml = (await read(part)) ?? '';
        const name = attributesOf(/<(?:\w+:)?table\b[^>]*>/.exec(xml)?.[0] ?? '').displayName;
        if (name !== undefined) tables.set(name, part);
      }
    out.set(unescapeXml(a.name), tables);
  }
  return out;
}

/** Whether a table's header cells in the model still name its columns. */
function headersHold(xml: string, sheet: WorkbookModel['sheets'][number]): boolean {
  const table = attributesOf(/<(?:\w+:)?table\b[^>]*>/.exec(xml)?.[0] ?? '');
  if (table.headerRowCount === '0') return true;
  const ref = parseRange(table.ref ?? '');
  const names = [...xml.matchAll(/<(?:\w+:)?tableColumn\b[^>]*>/g)].map((match) =>
    unescapeXml(attributesOf(match[0]).name ?? ''),
  );
  return names.every((name, i) => {
    const cell = sheet.cells[`${ref.r1}:${ref.c1 + i}`];
    return cell?.formula === undefined && String(cell?.value ?? '') === name;
  });
}

/** The tables of sheets kept in place, as Main has them (their written id kept). */
async function keepTables(
  out: Written,
  main: Package,
  workbook: string,
  inPlace: ReadonlyMap<string, string>,
  model: WorkbookModel,
): Promise<void> {
  if (!inPlace.size) return;
  const mainTables = await tablesBySheet((name) => main.content(name)?.toString('utf8'), workbook);
  const writtenTables = await tablesBySheet((name) => out.text(name), WRITTEN_WORKBOOK);
  for (const [name, mainName] of inPlace) {
    const sheet = model.sheets.find((one) => one.name === name);
    const theirs = mainTables.get(mainName);
    if (!sheet || !theirs) continue;
    for (const [display, writtenPart] of writtenTables.get(name) ?? []) {
      const mainPart = theirs.get(display);
      const xml = mainPart && main.content(mainPart)?.toString('utf8');
      if (!xml || !headersHold(xml, sheet)) continue;
      const written = must(await out.text(writtenPart), 'a listed table');
      if (written === xml) continue;
      const id = attributesOf(/<(?:\w+:)?table\b[^>]*>/.exec(written)?.[0] ?? '').id;
      out.put(
        writtenPart,
        id === undefined ? xml : xml.replace(/(<(?:\w+:)?table\b[^>]*?\sid=")[^"]*"/, `$1${id}"`),
      );
    }
  }
}

/** The calculation settings that decide a formula's value, which ExcelJS does not write. */
const VALUE_SETTINGS = ['fullPrecision', 'iterate', 'iterateCount', 'iterateDelta'];
const CALC_PR = /<((?:\w+:)?calcPr)\b([^>]*?)(\/?)>/;

/**
 * Main's calculation settings that decide values (precision as displayed,
 * iteration), put back on the <calcPr> ExcelJS wrote, which has only its own
 * (a full recalculation on opening).
 */
async function keepCalculation(out: Written, main: Package, workbook: string): Promise<void> {
  const mainTag = CALC_PR.exec(main.text(workbook) ?? '');
  if (!mainTag) return;
  const theirs = attributesOf(mainTag[0]);
  const kept = VALUE_SETTINGS.filter((name) => theirs[name] !== undefined);
  if (!kept.length) return;
  const xml = must(await out.text(WRITTEN_WORKBOOK), 'ExcelJS writes the workbook');
  // the rebuild always asks for a full recalculation on opening, so ExcelJS always writes one
  const tag = must(CALC_PR.exec(xml), 'the rebuild writes <calcPr>');
  // the values as Main's file has them, still escaped
  const attributes = kept.reduce(
    (text, name) =>
      `${text.replace(new RegExp(`\\s${name}="[^"]*"`), '')} ${name}="${theirs[name]}"`,
    tag[2],
  );
  out.put(
    WRITTEN_WORKBOOK,
    xml.replace(tag[0], () => `<${tag[1]}${attributes}${tag[3]}>`),
  );
}

/**
 * `written`, a workbook ExcelJS wrote from Main, with what it does not model
 * put back from Main. `inPlace` maps each sheet the rebuild kept in place
 * (by its name in the result) to its name in Main.
 */
export async function carryFromMain(
  written: Buffer,
  main: Package,
  inPlace: ReadonlyMap<string, string>,
  model: WorkbookModel,
): Promise<Buffer> {
  const workbook = workbookOf(main);
  if (!workbook) return written;
  const zip = await JSZip.loadAsync(written);
  const out = new Written(
    zip,
    main,
    must(await zip.file('[Content_Types].xml')?.async('string'), 'ExcelJS writes content types'),
  );
  await keepWorkbookParts(out, main, workbook);
  await keepCalculation(out, main, workbook);
  await keepPartRelationships(out, main);
  await keepTables(out, main, workbook, inPlace, model);
  await out.dropDangling();
  return out.done(written);
}
