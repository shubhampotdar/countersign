/**
 * Finding one's way around an .xlsx package (a zip of XML parts linked by
 * relationship files): where the workbook part is, and which part holds
 * each worksheet.
 */
import type JSZip from 'jszip';
import { Package, readPackage } from '../common/archive';
import { InvalidFileError } from '../common/errors';
import { DEFAULT_LIMITS, type Limits } from '../common/limits';
import { XmlText } from '../common/xml-edit';
import { parseRelationships, resolveTarget, type Relationship } from '../common/relationships';
import { mainPartOf, ROOT_RELATIONSHIPS } from '../common/main-part';
import { workbookSizeCheck } from './size-check';
import { must } from '../common/must';

export { parseRelationships, resolveTarget, type Relationship } from '../common/relationships';

export interface XlsxPackage {
  zip: JSZip;
  /** the verified package `zip` was made from, which writes it back (`Package.write`) */
  verified: Package;
  workbookPath: string;
  /** sheet name -> path of its part */
  sheetPaths: Map<string, string>;
  /** sheet names in workbook order */
  order: string[];
}

const WORKSHEET_RELATIONSHIP = /\/worksheet$/;

/** The folder a part is in. */
export function folderOf(part: string): string {
  return part.slice(0, part.lastIndexOf('/'));
}

/** Where the relationships of a part are stored: `dir/_rels/name.rels`. */
export function relsPathFor(part: string): string {
  const slash = part.lastIndexOf('/');
  return `${part.slice(0, slash)}/_rels/${part.slice(slash + 1)}.rels`;
}

export async function readRels(
  zip: JSZip,
  part: string,
  maxDepth = DEFAULT_LIMITS.depth,
): Promise<Relationship[]> {
  const xml = await zip.file(relsPathFor(part))?.async('string');
  if (!xml) return [];
  return parseRelationships(xml, maxDepth);
}

/** The text of a part that must exist (it was listed in the zip or found through a relationship). */
export async function partText(zip: JSZip, path: string): Promise<string> {
  const file = zip.file(path);
  if (!file)
    throw new InvalidFileError('damaged', 'The file is damaged: a part it refers to is missing.');
  return file.async('string');
}

/**
 * Read the package layout, from a verified package or from bytes read here
 * with the workbook limits; null when it is not a workbook whose sheets are
 * all worksheets.
 */
export async function openPackage(
  source: Buffer | Package,
  limits: Limits,
): Promise<XlsxPackage | null> {
  const pkg =
    source instanceof Package ? source : readPackage(source, limits, workbookSizeCheck(limits));
  const zip = pkg.jszip();
  // part names do not depend on case: root relationships stored as `_RELS/.rels` are written back
  // under the standard name, which every part of the writer reads (the sixteenth review, minor 4)
  const stored = Object.keys(zip.files).find(
    (name) => name !== ROOT_RELATIONSHIPS && name.toLowerCase() === ROOT_RELATIONSHIPS,
  );
  if (stored && !zip.file(ROOT_RELATIONSHIPS)) {
    zip.file(ROOT_RELATIONSHIPS, await must(zip.file(stored), 'a listed part').async('uint8array'));
    zip.remove(stored);
  }
  const contentTypes = await zip.file('[Content_Types].xml')?.async('string');
  if (!contentTypes) return null;
  // the workbook Excel opens, as every reader finds it (common/main-part.ts): refused elsewhere
  const main = mainPartOf(await zip.file(ROOT_RELATIONSHIPS)?.async('string'), limits.depth);
  if (main?.kind !== 'xlsx') return null;
  const workbookPath = main.part;
  const workbookXml = await zip.file(workbookPath)?.async('string');
  if (!workbookXml) return null;
  const workbookRels = await readRels(zip, workbookPath, limits.depth);
  const dir = folderOf(workbookPath);
  const sheetPaths = new Map<string, string>();
  const order: string[] = [];
  const workbook = new XmlText(workbookXml, ['workbook', 'sheets', 'sheet'], limits.depth);
  const root = workbook.root();
  const sheets = root?.name === 'workbook' ? workbook.childOf(root, 'sheets') : undefined;
  for (const sheet of sheets ? workbook.childrenOf(sheets, 'sheet') : []) {
    const attributes = workbook.attributes(sheet);
    const relId =
      attributes['r:id'] ?? Object.entries(attributes).find(([name]) => name.endsWith(':id'))?.[1];
    const rel = workbookRels.find((candidate) => candidate.id === relId);
    // chart sheets and dialog sheets are not supported
    if (!rel || !WORKSHEET_RELATIONSHIP.test(rel.type)) return null;
    const name = attributes.name;
    sheetPaths.set(name, resolveTarget(dir, rel.target));
    order.push(name);
  }
  return { zip, verified: pkg, workbookPath, sheetPaths, order };
}
