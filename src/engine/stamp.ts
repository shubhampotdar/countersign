/**
 * Version stamps. Every file the app hands out carries, in a custom document
 * property inside the package (docProps/custom.xml), which version it came
 * from. When a copy comes back (by email, from a shared drive...) we can place
 * it exactly: it becomes a draft against precisely what was sent.
 *
 * Custom properties are standard OOXML: Excel and Word keep them when saving,
 * and show them under File > Info > Properties > Advanced > Custom.
 *
 * Anyone can edit those properties, so the stamp also carries an HMAC-SHA256
 * of its other properties under the instance's secret: a copy whose stamp
 * still matches it was stamped by this instance, and nobody has changed the
 * stamp since.
 */
import { createHmac, timingSafeEqual } from 'node:crypto';
import type JSZip from 'jszip';
import { readPackage, type Package, type ScanProfile } from './common/archive';
import {
  CUSTOM_PROPERTIES,
  formOfPackage,
  PROPERTY_TYPES,
  relationshipType,
  type Form,
} from './common/namespaces';
import { canonicalJson } from './common/canonical-json';
import { InvalidFileError } from './common/errors';
import { limitsOf, type Limits, type ReadOptions } from './common/limits';
import { escapeXml } from './common/xml';
import { XmlText, type Splice, type XmlElement } from './common/xml-edit';
import { scanXml } from './common/xml-scan';
import { oneAtATime } from './common/one-at-a-time';
import { refuseNewFaults } from './common/written-faults';
import { readDocument } from './docx/parse';
import { readWorkbook } from './xlsx/workbook-package';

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

/**
 * The instance's stamp secret. Without it a stamp is written with no HMAC,
 * and no stamp reads as verified.
 */
export interface StampOptions extends ReadOptions {
  secret?: string | Uint8Array;
}

/** A stamp read from a copy, and whether its HMAC matched the secret. */
export interface StampReading {
  stamp: Stamp;
  verified: boolean;
}

/** The format id every user-defined custom property carries (fixed by the OOXML standard). */
const USER_DEFINED_FMTID = '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}';
/** Our properties are named CountersignVersionId, CountersignFile..., so we can find and replace them. */
const PREFIX = 'Countersign';

const CUSTOM_PART = 'docProps/custom.xml';
/** A stamp is under 2 KB; Office's own custom properties rarely reach a few. */
const MAX_CUSTOM_PART = 1024 * 1024;
const CONTENT_TYPES_PART = '[Content_Types].xml';
const PACKAGE_RELS_PART = '_rels/.rels';

const customOverride = (name: string): string =>
  `<Override PartName="/${escapeXml(name)}" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>`;
/** The relationship to the custom properties, in the package's own form (the fifteenth review, must 2). */
const customRelationship = (name: string, form: Form): string =>
  `<Relationship Id="rIdCountersignStamp" Type="${relationshipType(form, 'custom-properties')}" Target="${escapeXml(name)}"/>`;

/**
 * Whether a part name or relationship target names the custom properties
 * part. Part names ignore case (OPC), so docProps/Custom.xml is the same part.
 */
const isCustomPart = (name: string | undefined): boolean =>
  (name ?? '').replace(/^\//, '').toLowerCase() === CUSTOM_PART.toLowerCase();

/** The custom properties part under the name the package gives it, or the usual name when it has none. */
const customPartName = (pkg: Package): string => pkg.names.find(isCustomPart) ?? CUSTOM_PART;

/** The stamp reads only these parts; every other is carried as verified bytes. */
const STAMP_READS: ScanProfile = {
  reads: (name) => isCustomPart(name) || name === CONTENT_TYPES_PART || name === PACKAGE_RELS_PART,
};

const emptyProperties = (form: Form): string =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="${CUSTOM_PROPERTIES[form]}" xmlns:vt="${PROPERTY_TYPES[form]}"></Properties>`;

/** The property holding the HMAC of the others. */
const SIGNATURE_PROPERTY = 'Signature';
/** Separates stamp MACs from any other use of the same secret. */
const STAMP_FORMAT = 'countersign.stamp/1';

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

/** A part every Office package has; a file without it is not one. */
async function requiredPart(zip: JSZip, path: string): Promise<string> {
  const part = zip.file(path);
  if (!part) throw new InvalidFileError('wrong-kind', 'This file is not an Office document.');
  return part.async('string');
}

/** The stamp as property name (after the prefix) -> value, the form it is stored and signed in. */
function stampProperties(stamp: Stamp): Map<string, string> {
  const properties = new Map<string, string>();
  for (const [field, name] of FIELDS)
    if (stamp[field] !== undefined) properties.set(name, String(stamp[field]));
  return properties;
}

/** The hex HMAC of a stamp's properties (the known ones only, signature aside). */
function stampMac(properties: Map<string, string>, secret: string | Uint8Array): string {
  const signed: Record<string, string> = {};
  for (const [, name] of FIELDS) {
    const value = properties.get(name);
    if (value !== undefined) signed[name] = value;
  }
  const text = canonicalJson({ format: STAMP_FORMAT, properties: signed });
  return createHmac('sha256', secret).update(text, 'utf8').digest('hex');
}

function macMatches(expected: string, found: string | undefined): boolean {
  const want = Buffer.from(expected, 'hex');
  const got = Buffer.from(found ?? '', 'hex');
  return got.length === want.length && timingSafeEqual(got, want);
}

const unreadableProperties = (): InvalidFileError =>
  new InvalidFileError(
    'damaged',
    'The custom properties of the file are not laid out as Office lays them out, so its version stamp cannot be read.',
  );

/**
 * The file's custom properties part, checked: its size, and its layout, which
 * must be Office's (a root holding `property` elements, each holding its
 * value), so the linear reading and rewriting below see the same properties.
 * Returns the Countersign properties: name after the prefix -> value.
 */
function readCustomPart(
  pkg: Package,
  limits: Limits,
): { xml: string; ours: Map<string, string> } | null {
  const content = pkg.content(customPartName(pkg));
  if (!content) return null;
  if (content.length > MAX_CUSTOM_PART)
    throw new InvalidFileError(
      'unsafe',
      'The custom properties part of the file is far larger than a version stamp and the properties Office writes could make it.',
    );
  const ours = new Map<string, string>();
  let depth = 0;
  let current: string | undefined;
  scanXml(
    content,
    {
      open(local, element) {
        depth++;
        if (local === 'property' && (depth !== 2 || element.qualifiedName() !== 'property'))
          throw unreadableProperties();
        if (depth === 2) {
          const name = element.text('name') ?? '';
          current = name.startsWith(PREFIX) ? name.slice(PREFIX.length) : undefined;
        }
        // the first value of each of our properties is its text
        return depth === 3 && current !== undefined && !ours.has(current) ? 'collect' : 'ignore';
      },
      close(_, text) {
        if (depth === 3 && current !== undefined && typeof text === 'string')
          ours.set(current, text);
        depth--;
      },
    },
    limits.depth,
  );
  return { xml: content.toString('utf8'), ours };
}

/** The root of a part, which must be named `name`. */
function rootOf(part: XmlText, name: string, unreadable: () => Error): XmlElement {
  const root = part.root();
  if (root?.name !== name) throw unreadable();
  return root;
}

/** The custom properties with any earlier Countersign stamp replaced by this one. */
function stampedProperties(
  xml: string,
  properties: Map<string, string>,
  limits: Limits,
  form: Form,
): string {
  const part = new XmlText(xml, ['Properties', 'property'], limits.depth);
  const root = rootOf(part, 'Properties', unreadableProperties);
  const splices: Splice[] = [];
  // drop any earlier Countersign stamp, keep everybody else's properties; ids must be unique, from 2
  let pid = 1;
  for (const property of part.childrenOf(root, 'property')) {
    const { name, pid: id } = part.attributes(property);
    if ((name ?? '').startsWith(PREFIX))
      splices.push({ from: property.start, to: property.end, text: '' });
    else if (/^\d{1,9}$/.test(id ?? '')) pid = Math.max(pid, Number(id));
  }
  const written = [...properties]
    .map(([name, value]) => {
      pid++;
      return `<property fmtid="${USER_DEFINED_FMTID}" pid="${pid}" name="${PREFIX}${name}"><vt:lpwstr>${escapeXml(value)}</vt:lpwstr></property>`;
    })
    .join('');
  if (part.attribute(root, 'xmlns:vt') === undefined)
    splices.push({
      from: root.nameEnd,
      to: root.nameEnd,
      text: ` xmlns:vt="${PROPERTY_TYPES[form]}"`,
    });
  splices.push(part.appendTo(root, written));
  return part.spliced(splices);
}

const unreadablePackagePart = (): InvalidFileError =>
  new InvalidFileError(
    'damaged',
    'The file is damaged: its list of parts or of relationships is not laid out as Office lays it out.',
  );

/**
 * A package part (the content types, the package relationships) with `child`
 * added at the end of its root, unless the root already has a `childName`
 * element that `present` accepts.
 */
function withRootChild(
  xml: string,
  rootName: string,
  childName: string,
  present: (attributes: Record<string, string>) => boolean,
  child: string,
  limits: Limits,
): string {
  const part = new XmlText(xml, [rootName, childName], limits.depth);
  const root = rootOf(part, rootName, unreadablePackagePart);
  if (part.childrenOf(root, childName).some((element) => present(part.attributes(element))))
    return xml;
  return part.spliced([part.appendTo(root, child)]);
}

/** A copy of the file carrying the stamp, and its HMAC under `options.secret` when one is given. */
export async function stampPackage(
  buf: Buffer,
  stamp: Stamp,
  options: StampOptions = {},
): Promise<Buffer> {
  return oneAtATime(async () => {
    const limits = limitsOf(options);
    const pkg = readPackage(buf, limits, STAMP_READS);
    const form = formOfPackage(pkg);
    const existing = readCustomPart(pkg, limits)?.xml ?? emptyProperties(form);
    const zip = pkg.jszip();
    const properties = stampProperties(stamp);
    if (options.secret !== undefined)
      properties.set(SIGNATURE_PROPERTY, stampMac(properties, options.secret));
    // stamped under its own name: a second part differing only in case is a duplicate
    const partName = customPartName(pkg);
    zip.file(partName, stampedProperties(existing, properties, limits, form));
    const contentTypes = await requiredPart(zip, CONTENT_TYPES_PART);
    zip.file(
      CONTENT_TYPES_PART,
      withRootChild(
        contentTypes,
        'Types',
        'Override',
        (override) => isCustomPart(override.PartName),
        customOverride(partName),
        limits,
      ),
    );
    const rels = await requiredPart(zip, PACKAGE_RELS_PART);
    zip.file(
      PACKAGE_RELS_PART,
      withRootChild(
        rels,
        'Relationships',
        'Relationship',
        (relationship) => isCustomPart(relationship.Target),
        customRelationship(partName, form),
        limits,
      ),
    );
    const written = await pkg.write(zip);
    refuseNewFaults(
      [buf],
      written,
      (bytes) =>
        pkg.has('word/document.xml')
          ? readDocument(bytes, limits)
          : pkg.has('xl/workbook.xml')
            ? readWorkbook(bytes, limits)
            : readPackage(bytes, limits),
      'The stamped copy',
    );
    return written;
  });
}

/** The stamp in a copy and whether it verified under `options.secret`, or null when it has none. */
export async function readStamp(
  buf: Buffer,
  options: StampOptions = {},
): Promise<StampReading | null> {
  return oneAtATime(async () => {
    const limits = limitsOf(options);
    const values = readCustomPart(readPackage(buf, limits, STAMP_READS), limits)?.ours;
    if (!values) return null;
    const versionId = values.get('VersionId');
    const fileId = values.get('FileId');
    if (!versionId || !fileId) return null;
    const stamp: Stamp = {
      versionId: Number(versionId),
      fileId: Number(fileId),
      fileName: values.get('File') ?? '',
      label: values.get('Version') ?? '',
      sha256: values.get('Sha256') ?? '',
      downloadedAt: values.get('DownloadedAt') ?? '',
      downloadedBy: values.get('DownloadedBy'),
    };
    const verified =
      options.secret !== undefined &&
      macMatches(stampMac(values, options.secret), values.get(SIGNATURE_PROPERTY));
    return { stamp, verified };
  });
}
