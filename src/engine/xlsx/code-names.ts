/**
 * VBA code names: the names a workbook's macros call the workbook and each
 * sheet by (`<workbookPr codeName>`, `<sheetPr codeName>`), apart from the
 * names a person sees. Both writers keep them (eleventh review, must 4): the
 * patch writer by leaving Main's parts as they are, the rebuild by putting
 * them back after ExcelJS, which drops them. A sheet a merge adds keeps the
 * code name its side gave it, unless another sheet already has that name.
 */
import JSZip from 'jszip';
import type { Package } from '../common/archive';
import type { Limits } from '../common/limits';
import { escapeXml, unescapeXml } from '../common/xml';
import { XmlText } from '../common/xml-edit';
import { workbookParts } from './items-read';
import { folderOf, parseRelationships, relsPathFor, resolveTarget } from './package';

const SHEET_CODE_NAME = /<(?:\w+:)?sheetPr\b[^>]*?\bcodeName="([^"]*)"/;
const WORKBOOK_CODE_NAME = /<(?:\w+:)?workbookPr\b[^>]*?\bcodeName="([^"]*)"/;

export interface CodeNames {
  workbook?: string;
  /** sheet name (as the package names it) -> its code name */
  sheets: Map<string, string>;
}

/** A sheet part's code name, read from the part before its cells. */
export function sheetCodeName(bytes: Buffer | undefined): string | undefined {
  if (!bytes) return undefined;
  const at = bytes.indexOf('sheetData');
  const head = bytes.subarray(0, at < 0 ? bytes.length : at).toString('utf8');
  const found = SHEET_CODE_NAME.exec(head)?.[1];
  return found === undefined ? undefined : unescapeXml(found);
}

/** The code names a package gives its workbook and sheets. */
export function codeNamesOf(pkg: Package, limits: Limits): CodeNames {
  const parts = workbookParts(pkg, limits);
  const sheets = new Map<string, string>();
  if (!parts) return { sheets };
  const workbook = WORKBOOK_CODE_NAME.exec(pkg.text(parts.workbook) ?? '')?.[1];
  for (const [name, path] of parts.sheets) {
    const code = sheetCodeName(pkg.content(path));
    if (code !== undefined) sheets.set(name, code);
  }
  return { ...(workbook === undefined ? {} : { workbook: unescapeXml(workbook) }), sheets };
}

/** The part's root element with `codeName` set on its child `child`, written first when there is none. */
function withCodeName(xml: string, root: string, child: string, code: string, maxDepth: number) {
  const part = new XmlText(xml, [`*:${root}`, `*:${child}`], maxDepth);
  const top = part.root();
  if (!top) return xml;
  const existing = part.childOf(top, `*:${child}`);
  if (existing) return part.spliced([part.setAttribute(existing, 'codeName', code)]);
  const prefix = /^(\w+:)/.exec(top.name)?.[1] ?? '';
  return part.spliced([
    {
      from: top.openEnd,
      to: top.openEnd,
      text: `<${prefix}${child} codeName="${escapeXml(code)}"/>`,
    },
  ]);
}

/**
 * `written` (a workbook ExcelJS wrote) with these code names put back: the
 * workbook's, and each sheet's by its name in the written file.
 */
export async function keepCodeNames(
  written: Buffer,
  names: CodeNames,
  limits: Limits,
): Promise<Buffer> {
  if (names.workbook === undefined && !names.sheets.size) return written;
  const zip = await JSZip.loadAsync(written);
  const workbookPath = 'xl/workbook.xml';
  const workbookXml = await zip.file(workbookPath)?.async('string');
  if (workbookXml === undefined) return written;
  if (names.workbook !== undefined) {
    // workbookPr comes after fileVersion and fileSharing: put a new one after them
    let xml = workbookXml;
    if (/<(\w+:)?workbookPr\b/.test(xml)) {
      xml = withCodeName(xml, 'workbook', 'workbookPr', names.workbook, limits.depth);
    } else {
      const after =
        /<(?:\w+:)?(?:fileSharing|fileVersion)\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:\w+:)?(?:fileSharing|fileVersion)>)/g;
      let end = -1;
      for (const match of xml.matchAll(after)) end = (match.index ?? 0) + match[0].length;
      const element = `<workbookPr codeName="${escapeXml(names.workbook)}"/>`;
      xml =
        end >= 0
          ? xml.slice(0, end) + element + xml.slice(end)
          : withCodeName(xml, 'workbook', 'workbookPr', names.workbook, limits.depth);
    }
    zip.file(workbookPath, xml);
  }
  const rels = parseRelationships(
    (await zip.file(relsPathFor(workbookPath))?.async('string')) ?? '',
    limits.depth,
  );
  const sheets = new XmlText(workbookXml, ['*:workbook', '*:sheets', '*:sheet'], limits.depth);
  for (const sheet of sheets.named('*:sheet')) {
    const attributes = sheets.attributes(sheet);
    const code = names.sheets.get(attributes.name ?? '');
    const id = Object.entries(attributes).find(([key]) => /(^|:)id$/.test(key))?.[1];
    const rel = rels.find((candidate) => candidate.id === id);
    if (code === undefined || !rel) continue;
    const path = resolveTarget(folderOf(workbookPath), rel.target);
    const xml = await zip.file(path)?.async('string');
    if (xml === undefined) continue;
    zip.file(path, withCodeName(xml, 'worksheet', 'sheetPr', code, limits.depth));
  }
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
