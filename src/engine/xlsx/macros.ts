/**
 * Macros through the rebuild writer. ExcelJS does not read a workbook's VBA
 * project (xl/vbaProject.bin and its signature), so a workbook it writes has
 * none; the patch writer copies every part it does not change. After a
 * rebuild, Main's macros are put back as Main had them: the part and the
 * parts it relates to, byte for byte, its relationship from the workbook, and
 * the content types that make Excel load them. Whether or not it has macros,
 * the workbook keeps Main's own content type (an .xlsm, a template): Excel
 * opens the file by it.
 */
import { isRelationshipType } from '../common/namespaces';
import { isInternalTarget } from '../common/relationships';
import JSZip from 'jszip';
import { contentTypeOf } from '../common/content-types';
import type { Package } from '../common/archive';
import { must } from '../common/must';
import { escapeXml } from '../common/xml';
import {
  folderOf,
  parseRelationships,
  relsPathFor,
  resolveTarget,
  type Relationship,
} from './package';

const VBA_PROJECT = /\/vbaProject$/;
/** The workbook part ExcelJS writes. */
const WRITTEN_WORKBOOK = 'xl/workbook.xml';

/** The content type of a part in a package's [Content_Types].xml, by override or by extension. */
export { contentTypeOf };

/** Main's workbook part. */
function workbookOf(main: Package): string | undefined {
  const root = parseRelationships(main.text('_rels/.rels') ?? '');
  const office = root.find((rel) => isRelationshipType(rel.type, 'officeDocument'));
  return office ? main.nameOf(resolveTarget('', office.target)) : undefined;
}

/** Main's workbook part and its VBA project relationship, if it has one. */
function macrosOf(main: Package): { workbook: string; project: Relationship } | undefined {
  const workbook = workbookOf(main);
  if (!workbook) return undefined;
  const project = parseRelationships(main.text(relsPathFor(workbook)) ?? '').find(
    (rel) => VBA_PROJECT.test(rel.type) && isInternalTarget(rel.mode),
  );
  return project ? { workbook, project } : undefined;
}

/** Whether Main's file holds macros the rebuild writer would lose. */
export function hasMacros(main: Package): boolean {
  return macrosOf(main) !== undefined;
}

/** The written content types with the workbook declared as Main declares its own. */
function withMainsWorkbookType(types: string, main: Package): string {
  const workbook = workbookOf(main);
  const wanted = workbook && contentTypeOf(main.text('[Content_Types].xml') ?? '', workbook);
  const now = contentTypeOf(types, WRITTEN_WORKBOOK);
  if (!wanted || !now || wanted === now) return types;
  return types.replace(
    new RegExp(`(<Override\\b[^>]*PartName="/${WRITTEN_WORKBOOK}"[^>]*ContentType=")[^"]*"`),
    `$1${escapeXml(wanted)}"`,
  );
}

/** `written`, a workbook ExcelJS wrote from Main, with Main's macros put back and its workbook's content type. */
export async function keepMacros(written: Buffer, main: Package): Promise<Buffer> {
  const macros = macrosOf(main);
  const mainTypes = main.text('[Content_Types].xml') ?? '';
  const zip = await JSZip.loadAsync(written);
  const types = withMainsWorkbookType(
    must(await zip.file('[Content_Types].xml')?.async('string'), 'ExcelJS writes content types'),
    main,
  );
  if (!macros) {
    if (types === (await zip.file('[Content_Types].xml')?.async('string'))) return written;
    zip.file('[Content_Types].xml', types);
    return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  }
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
      if (isInternalTarget(rel.mode)) parts.push(resolveTarget(folderOf(project), rel.target));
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
  zip.file('[Content_Types].xml', types.replace('</Types>', `${overrides.join('')}</Types>`));
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
