/**
 * Version stamps. Every file the app hands out carries, in a custom document
 * property inside the package (docProps/custom.xml), which version it came
 * from. When a copy comes back (by email, from a shared drive...) we can place
 * it exactly: it becomes a draft against precisely what was sent.
 *
 * Custom properties are standard OOXML: Excel and Word keep them when saving,
 * and show them under File > Info > Properties > Advanced > Custom.
 */
import type JSZip from 'jszip';
import { openArchive } from './common/archive';
import { limitsOf, type ReadOptions } from './common/limits';
import { escapeXml } from './common/xml';

export interface Stamp {
  versionId: number;
  fileId: number;
  fileName: string;
  /** e.g. "Main version 3 (Sent to tenant)" */
  label: string;
  /** SHA-256 of the stored version the copy was made from */
  sha256: string;
  downloadedAt: string;
  downloadedBy?: string;
}

const PROPERTIES_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties';
const VTYPES_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';
/** The format id every user-defined custom property carries (fixed by the OOXML standard). */
const USER_DEFINED_FMTID = '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}';
/** Our properties are named CountersignVersionId, CountersignFile..., so we can find and replace them. */
const PREFIX = 'Countersign';

const CUSTOM_PART = 'docProps/custom.xml';
const CONTENT_TYPES_PART = '[Content_Types].xml';
const PACKAGE_RELS_PART = '_rels/.rels';

const CUSTOM_OVERRIDE =
  '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>';
const CUSTOM_RELATIONSHIP =
  '<Relationship Id="rIdCountersignStamp" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>';

const EMPTY_PROPERTIES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="${PROPERTIES_NS}" xmlns:vt="${VTYPES_NS}"></Properties>`;

/** Stamp field -> property name after the prefix. */
const FIELDS: Array<[keyof Stamp, string]> = [
  ['versionId', 'VersionId'],
  ['fileId', 'FileId'],
  ['fileName', 'File'],
  ['label', 'Version'],
  ['sha256', 'Sha256'],
  ['downloadedAt', 'DownloadedAt'],
  ['downloadedBy', 'DownloadedBy'],
];

/** The entities `escapeXml` writes, decoded again. */
function unescapeStampValue(text: string): string {
  return text
    .replace(/&quot;/g, '"')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&');
}

/** A part every Office package has; a file without it is not one. */
async function requiredPart(zip: JSZip, path: string): Promise<string> {
  const part = zip.file(path);
  if (!part) throw new Error(`Not an Office file (${path} missing)`);
  return part.async('string');
}

/** The custom properties with any earlier Countersign stamp replaced by this one. */
function stampedProperties(xml: string, stamp: Stamp): string {
  // drop any earlier Countersign stamp, keep everybody else's properties
  let out = xml.replace(
    new RegExp(`<property\\b[^>]*name="${PREFIX}[^"]*"[^>]*>[\\s\\S]*?</property>`, 'g'),
    '',
  );
  // property ids must be unique in the part, and start at 2
  const usedIds = [...out.matchAll(/pid="(\d+)"/g)].map((match) => Number(match[1]));
  let pid = Math.max(1, ...usedIds);
  const properties = FIELDS.filter(([field]) => stamp[field] !== undefined && stamp[field] !== null)
    .map(([field, name]) => {
      pid++;
      const value = escapeXml(String(stamp[field]));
      return `<property fmtid="${USER_DEFINED_FMTID}" pid="${pid}" name="${PREFIX}${name}"><vt:lpwstr>${value}</vt:lpwstr></property>`;
    })
    .join('');
  if (/<Properties\b[^>]*\/>/.test(out))
    out = out.replace(/<Properties\b([^>]*)\/>/, `<Properties$1>${properties}</Properties>`);
  else out = out.replace('</Properties>', `${properties}</Properties>`);
  if (!/xmlns:vt=/.test(out))
    out = out.replace('<Properties', `<Properties xmlns:vt="${VTYPES_NS}"`);
  return out;
}

export async function stampPackage(
  buf: Buffer,
  stamp: Stamp,
  options?: ReadOptions,
): Promise<Buffer> {
  const zip = await openArchive(buf, limitsOf(options));
  const existing = (await zip.file(CUSTOM_PART)?.async('string')) ?? EMPTY_PROPERTIES;
  zip.file(CUSTOM_PART, stampedProperties(existing, stamp));
  const contentTypes = await requiredPart(zip, CONTENT_TYPES_PART);
  if (!contentTypes.includes('/docProps/custom.xml'))
    zip.file(CONTENT_TYPES_PART, contentTypes.replace('</Types>', `${CUSTOM_OVERRIDE}</Types>`));
  const rels = await requiredPart(zip, PACKAGE_RELS_PART);
  if (!rels.includes('docProps/custom.xml'))
    zip.file(
      PACKAGE_RELS_PART,
      rels.replace('</Relationships>', `${CUSTOM_RELATIONSHIP}</Relationships>`),
    );
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

/** The stamp in a copy, or null when it has none. */
export async function readStamp(buf: Buffer, options?: ReadOptions): Promise<Stamp | null> {
  const zip = await openArchive(buf, limitsOf(options));
  const xml = await zip.file(CUSTOM_PART)?.async('string');
  if (!xml) return null;
  const property = new RegExp(
    `<property\\b[^>]*name="${PREFIX}([^"]*)"[^>]*>[\\s\\S]*?<vt:\\w+>([\\s\\S]*?)</vt:\\w+>[\\s\\S]*?</property>`,
    'g',
  );
  const values: Record<string, string> = {};
  for (const match of xml.matchAll(property)) values[match[1]] = unescapeStampValue(match[2]);
  if (!values.VersionId || !values.FileId) return null;
  return {
    versionId: Number(values.VersionId),
    fileId: Number(values.FileId),
    fileName: values.File ?? '',
    label: values.Version ?? '',
    sha256: values.Sha256 ?? '',
    downloadedAt: values.DownloadedAt ?? '',
    downloadedBy: values.DownloadedBy,
  };
}
