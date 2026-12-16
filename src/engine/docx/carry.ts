/**
 * Carrying what XML taken from another version points at. A paragraph,
 * header or note taken from the draft names its pictures, links, charts and
 * headers by relationship ids of the draft's package, which mean something
 * else, or nothing, in Main's. Each such id is carried: the relationship is
 * added to Main's part (its target part copied, with the parts it points at
 * in turn), and the id rewritten to the new one. A part Main already has
 * with the same bytes is not copied again.
 */
import type JSZip from 'jszip';
import { isInternalTarget } from '../common/relationships';
import type { Element } from '@xmldom/xmldom';
import type { Package } from '../common/archive';
import type { Limits } from '../common/limits';
import { isRelationshipsNamespace, PACKAGE_RELATIONSHIPS } from '../common/namespaces';
import { escapeXml } from '../common/xml';
import { folderOf, parseRelationships, relsPathFor, resolveTarget } from '../xlsx/package';
import { childElements } from './word-xml';

const CONTENT_TYPES = '[Content_Types].xml';

interface Rel {
  id: string;
  type?: string;
  target: string;
  external: boolean;
  /** the TargetMode as written, kept when the relationship is carried */
  mode?: string;
}

/** The target of a relationship from a part in `folder` to the part at `path`, as Word writes it. */
export function relativeTarget(folder: string, path: string): string {
  const from = folder.split('/').filter(Boolean);
  const to = path.split('/');
  let same = 0;
  while (same < from.length && same < to.length - 1 && from[same] === to[same]) same++;
  return [...from.slice(same).map(() => '..'), ...to.slice(same)].join('/');
}

const escapeRegExp = (text: string): string => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

/** The content type a content types part declares for a part by name. */
function overrideType(types: string, path: string): string | undefined {
  const element = new RegExp(`<Override\\b[^>]*PartName="/${escapeRegExp(path)}"[^>]*>`, 'i').exec(
    types,
  )?.[0];
  return element ? /ContentType="([^"]*)"/.exec(element)?.[1] : undefined;
}

/** The content type a content types part gives an extension. */
function defaultType(types: string, extension: string): string | undefined {
  const element = new RegExp(
    `<Default\\b[^>]*Extension="${escapeRegExp(extension)}"[^>]*>`,
    'i',
  ).exec(types)?.[0];
  return element ? /ContentType="([^"]*)"/.exec(element)?.[1] : undefined;
}

const sameBytes = (a: Uint8Array | undefined, b: Uint8Array | undefined): boolean =>
  a === undefined || b === undefined ? a === b : Buffer.compare(a, b) === 0;

export class PartCarrier {
  /** relationships of Main's parts, as they stand with what was added */
  private readonly rels = new Map<string, Rel[]>();
  private readonly changedRels = new Set<string>();
  private types: string | undefined;
  /** source package -> its part name -> the name it has in Main's */
  private readonly placed = new Map<Package, Map<string, string | undefined>>();

  constructor(
    private readonly zip: JSZip,
    private readonly main: Package,
    private readonly limits: Limits,
  ) {}

  private relsOf(pkg: Package, part: string): Rel[] {
    const text = pkg.text(relsPathFor(part));
    if (!text) return [];
    return parseRelationships(text, this.limits.depth).map((rel) => ({
      id: rel.id,
      type: rel.type,
      target: rel.target,
      external: !isInternalTarget(rel.mode),
      mode: rel.mode,
    }));
  }

  private mainRels(part: string): Rel[] {
    let list = this.rels.get(part);
    if (!list) {
      list = this.relsOf(this.main, part);
      this.rels.set(part, list);
    }
    return list;
  }

  /** The id of a relationship of Main's `part` to `target`, added when Main's has none. */
  addRelationship(
    part: string,
    type: string | undefined,
    target: string,
    external: boolean,
    mode?: string,
  ): string {
    const list = this.mainRels(part);
    const found = list.find(
      (rel) => rel.type === type && rel.target === target && rel.external === external,
    );
    if (found) return found.id;
    let n = list.length + 1;
    while (list.some((rel) => rel.id === `rIdCs${n}`)) n++;
    const id = `rIdCs${n}`;
    list.push({ id, type, target, external, mode });
    this.changedRels.add(part);
    return id;
  }

  private contentTypes(): string {
    this.types ??= this.main.text(CONTENT_TYPES) ?? '';
    return this.types;
  }

  /** Main's content types gain `path`'s: `sourcePath`'s in `from`, or `fallback`. */
  addContentType(
    from: Package | undefined,
    sourcePath: string,
    path: string,
    fallback?: string,
  ): void {
    const theirs = from?.text(CONTENT_TYPES) ?? '';
    const ours = this.contentTypes();
    const type = overrideType(theirs, sourcePath) ?? fallback;
    if (type) {
      if (overrideType(ours, path) === undefined)
        this.types = ours.replace(
          /<\/Types>\s*$/,
          `<Override PartName="/${escapeXml(path)}" ContentType="${escapeXml(type)}"/></Types>`,
        );
      return;
    }
    const extension = /\.([^./]+)$/.exec(path)?.[1];
    if (!extension || defaultType(ours, extension) !== undefined) return;
    const theirDefault = defaultType(theirs, extension);
    if (theirDefault)
      this.types = ours.replace(
        /<\/Types>\s*$/,
        `<Default Extension="${escapeXml(extension)}" ContentType="${escapeXml(theirDefault)}"/></Types>`,
      );
  }

  /** A name for a new part, like `path` and not in Main's package. */
  private freeName(path: string): string {
    const taken = new Set(Object.keys(this.zip.files).map((name) => name.toLowerCase()));
    if (!taken.has(path.toLowerCase())) return path;
    const match = /^(.*?)(\d*)(\.[^./]+)?$/.exec(path);
    const stem = match?.[1] ?? path;
    const extension = match?.[3] ?? '';
    let n = 1;
    while (taken.has(`${stem}${n}${extension}`.toLowerCase())) n++;
    return `${stem}${n}${extension}`;
  }

  /** Whether Main's part at `path` is the same as `from`'s, relationships and all. */
  private sameAsMain(from: Package, path: string): boolean {
    return (
      this.main.has(path) &&
      sameBytes(from.content(path), this.main.content(path)) &&
      sameBytes(from.content(relsPathFor(path)), this.main.content(relsPathFor(path)))
    );
  }

  /** The name `from`'s part has in Main's package, copying it (and what it points at) when needed. */
  private place(from: Package, path: string): string | undefined {
    let names = this.placed.get(from);
    if (!names) {
      names = new Map();
      this.placed.set(from, names);
    }
    if (names.has(path)) return names.get(path);
    if (from === this.main || this.sameAsMain(from, path)) {
      names.set(path, path);
      return path;
    }
    const bytes = from.content(path);
    if (!bytes) {
      names.set(path, undefined);
      return undefined;
    }
    const name = this.freeName(path);
    names.set(path, name);
    this.zip.file(name, bytes, { binary: true, createFolders: false });
    this.addContentType(from, path, name);
    // what the part points at, with the ids it already uses
    const rels = this.relsOf(from, path);
    if (rels.length) {
      const out = rels.map((rel) => {
        if (rel.external) return rel;
        const placed = this.place(from, resolveTarget(folderOf(path), rel.target));
        return placed ? { ...rel, target: relativeTarget(folderOf(name), placed) } : rel;
      });
      this.rels.set(name, out);
      this.changedRels.add(name);
    }
    return name;
  }

  /**
   * The id in Main's `toPart` of the relationship `id` of `from`'s
   * `fromPart`, carried; undefined when `from` has no such relationship.
   */
  carry(from: Package, fromPart: string, id: string, toPart: string): string | undefined {
    if (from === this.main && fromPart === toPart) return id;
    const rel = this.relsOf(from, fromPart).find((candidate) => candidate.id === id);
    if (!rel) return undefined;
    if (rel.external) return this.addRelationship(toPart, rel.type, rel.target, true, rel.mode);
    const placed = this.place(from, resolveTarget(folderOf(fromPart), rel.target));
    if (!placed) return undefined;
    return this.addRelationship(toPart, rel.type, relativeTarget(folderOf(toPart), placed), false);
  }

  /** Rewrites every relationship id in `element` (and what it holds) from `from`'s `fromPart` to Main's `toPart`. */
  carryElement(from: Package, fromPart: string, element: Element, toPart: string): void {
    if (from === this.main && fromPart === toPart) return;
    const pending = [element];
    for (let next = pending.pop(); next; next = pending.pop()) {
      const { attributes } = next;
      for (let k = 0; k < attributes.length; k++) {
        const attribute = attributes.item(k);
        // either form's namespace: a Strict document's ids are carried too (the fifteenth review, must 2)
        if (!attribute || !isRelationshipsNamespace(attribute.namespaceURI)) continue;
        const carried = this.carry(from, fromPart, attribute.value, toPart);
        if (carried !== undefined && carried !== attribute.value)
          next.setAttribute(attribute.name, carried);
      }
      for (const child of childElements(next)) pending.push(child);
    }
  }

  /** Writes the relationships and content types that changed into the package being written. */
  flush(): void {
    for (const part of this.changedRels) {
      const list = this.rels.get(part) ?? [];
      const body = list
        .map(
          (rel) =>
            `<Relationship Id="${escapeXml(rel.id)}"${rel.type ? ` Type="${escapeXml(rel.type)}"` : ''} Target="${escapeXml(rel.target)}"${rel.external ? ` TargetMode="${escapeXml(rel.mode ?? 'External')}"` : ''}/>`,
        )
        .join('');
      this.zip.file(
        relsPathFor(part),
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${PACKAGE_RELATIONSHIPS}">${body}</Relationships>`,
      );
    }
    if (this.types !== undefined && this.types !== (this.main.text(CONTENT_TYPES) ?? ''))
      this.zip.file(CONTENT_TYPES, this.types);
  }
}
