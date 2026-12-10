/**
 * Macros through the rebuild writer. ExcelJS does not read a workbook's VBA
 * project (xl/vbaProject.bin and its signature), so a workbook it writes has
 * none; the patch writer copies every part it does not change. After a
 * rebuild, Main's macros are put back as Main had them: the part and the
 * parts it relates to, byte for byte, its relationship from the workbook, and
 * the content types that make Excel load them.
 */
import JSZip from 'jszip';
import type { Package } from '../common/archive';
import { must } from '../common/must';
import { attributesOf, escapeXml } from '../common/xml';
import {
  folderOf,
  parseRelationships,
  relsPathFor,
  resolveTarget,
  type Relationship,
} from './package';

const VBA_PROJECT = /\/vbaProject$/;
const MACRO_WORKBOOK = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const PLAIN_WORKBOOK = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
/** The workbook part ExcelJS writes. */
const WRITTEN_WORKBOOK = 'xl/workbook.xml';

/** The content type of a part in a package's [Content_Types].xml, by override or by extension. */
export function contentTypeOf(types: string, part: string): string | undefined {
  for (const tag of types.match(/<Override\b[^>]*>/g) ?? []) {
    const { PartName, ContentType } = attributesOf(tag);
    if (PartName?.toLowerCase() === `/${part}`.toLowerCase()) return ContentType;
  }
  const extension = part.slice(part.lastIndexOf('.') + 1).toLowerCase();
  for (const tag of types.match(/<Default\b[^>]*>/g) ?? []) {
    const { Extension, ContentType } = attributesOf(tag);
    if (Extension?.toLowerCase() === extension) return ContentType;
  }
  return undefined;
}

/** Main's workbook part and its VBA project relationship, if it has one. */
function macrosOf(main: Package): { workbook: string; project: Relationship } | undefined {
  const root = parseRelationships(main.text('_rels/.rels') ?? '');
  const office = root.find((rel) => rel.type.endsWith('/officeDocument'));
  if (!office) return undefined;
  const workbook = resolveTarget('', office.target);
  const project = parseRelationships(main.text(relsPathFor(workbook)) ?? '').find(
    (rel) => VBA_PROJECT.test(rel.type) && rel.mode !== 'External',
  );
  return project ? { workbook, project } : undefined;
}

/** Whether Main's file holds macros the rebuild writer would lose. */
export function hasMacros(main: Package): boolean {
  return macrosOf(main) !== undefined;
}

/** `written`, a workbook ExcelJS wrote from Main, with Main's macros put back. */
export async function keepMacros(written: Buffer, main: Package): Promise<Buffer> {
  const macros = macrosOf(main);
  if (!macros) return written;
  const mainTypes = main.text('[Content_Types].xml') ?? '';
  const zip = await JSZip.loadAsync(written);
  const types = must(
    await zip.file('[Content_Types].xml')?.async('string'),
    'ExcelJS writes content types',
  );
  const workbookRels = relsPathFor(WRITTEN_WORKBOOK);
  let rels = must(
    await zip.file(workbookRels)?.async('string'),
    'ExcelJS writes the workbook relationships',
  );
  const overrides: string[] = [];

  // the project, and what its own relationships point at (its signature), one level down
  const project = resolveTarget(folderOf(macros.workbook), macros.project.target);
  const parts = [project];
  const projectRels = main.text(relsPathFor(project));
  if (projectRels) {
    for (const rel of parseRelationships(projectRels))
      if (rel.mode !== 'External') parts.push(resolveTarget(folderOf(project), rel.target));
    zip.file(relsPathFor(project), projectRels);
  }
  for (const part of parts) {
    const content = main.content(part);
    if (!content) continue;
    zip.file(part, content);
    const type = contentTypeOf(mainTypes, part);
    if (type && contentTypeOf(types, part) !== type)
      overrides.push(`<Override PartName="/${escapeXml(part)}" ContentType="${escapeXml(type)}"/>`);
  }

  const taken = new Set(parseRelationships(rels).map((rel) => rel.id));
  let n = 1;
  while (taken.has(`rIdVba${n}`)) n++;
  rels = rels.replace(
    '</Relationships>',
    `<Relationship Id="rIdVba${n}" Type="${escapeXml(macros.project.type)}" Target="/${escapeXml(project)}"/></Relationships>`,
  );
  zip.file(workbookRels, rels);
  zip.file(
    '[Content_Types].xml',
    types
      .replace(PLAIN_WORKBOOK, MACRO_WORKBOOK)
      .replace('</Types>', `${overrides.join('')}</Types>`),
  );
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
