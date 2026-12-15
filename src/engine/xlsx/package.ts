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
import { workbookSizeCheck } from './size-check';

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

export interface Relationship {
  id: string;
  type: string;
  target: string;
  mode?: string;
}

const WORKSHEET_RELATIONSHIP = /\/worksheet$/;
const OFFICE_DOCUMENT_RELATIONSHIP = /\/officeDocument$/;

/** The part a relationship target points at, from the folder of the part that has the relationship. */
export function resolveTarget(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = `${baseDir}/${target}`.split('/');
  const out: string[] = [];
  for (const part of parts) {
    if (part === '..') out.pop();
    else if (part && part !== '.') out.push(part);
  }
  return out.join('/');
}

/** The folder a part is in. */
export function folderOf(part: string): string {
  return part.slice(0, part.lastIndexOf('/'));
}

/** Where the relationships of a part are stored: `dir/_rels/name.rels`. */
export function relsPathFor(part: string): string {
  const slash = part.lastIndexOf('/');
  return `${part.slice(0, slash)}/_rels/${part.slice(slash + 1)}.rels`;
}

/** The relationships in a relationships part, read through the scanner; none when the part is missing or empty (''), or its root is not `Relationships`. */
export function parseRelationships(xml: string, maxDepth = DEFAULT_LIMITS.depth): Relationship[] {
  // a part with no relationships may be absent, or empty: neither is damage
  if (!xml.trim()) return [];
  const part = new XmlText(xml, ['Relationships', 'Relationship'], maxDepth);
  const root = part.root();
  if (root?.name !== 'Relationships') return [];
  return part.childrenOf(root, 'Relationship').map((element) => {
    const attributes = part.attributes(element);
    return {
      id: attributes.Id,
      type: attributes.Type,
      target: attributes.Target,
      mode: attributes.TargetMode,
    };
  });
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
  const contentTypes = await zip.file('[Content_Types].xml')?.async('string');
  if (!contentTypes) return null;
  const rootRels = await zip.file('_rels/.rels')?.async('string');
  const officeDocument = rootRels
    ? parseRelationships(rootRels, limits.depth).find((rel) =>
        OFFICE_DOCUMENT_RELATIONSHIP.test(rel.type ?? ''),
      )
    : undefined;
  const workbookPath = officeDocument
    ? resolveTarget('', officeDocument.target)
    : 'xl/workbook.xml';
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
