/**
 * Relationships parts, read the one way every reader reads them: the root
 * relationships (common/main-part.ts) and every part's own (xlsx/package.ts,
 * which re-exports these).
 */
import { DEFAULT_LIMITS } from './limits';
import { PACKAGE_RELATIONSHIPS } from './namespaces';
import { XmlText, type XmlElement } from './xml-edit';

export interface Relationship {
  id: string;
  type: string;
  target: string;
  mode?: string;
}

/**
 * Whether a relationship's target is a part inside the package: its TargetMode
 * absent or exactly `Internal`. Anything else (`External`, `external`,
 * a value Office does not know) is outside the file and never read as a part
 * (the server's twelfth look: a lower-case `external` was read as inside).
 */
export function isInternalTarget(mode: string | undefined): boolean {
  return mode === undefined || mode === 'Internal';
}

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

/** The relationships in a relationships part, read through the scanner; none when the part is missing or empty (''), or its root is not `Relationships`. */
export function parseRelationships(xml: string, maxDepth = DEFAULT_LIMITS.depth): Relationship[] {
  return readRelationships(xml, maxDepth).relationships;
}

/**
 * A relationships part read by namespace, as Office reads it, not by prefix
 * (the server's eleventh look: a `Relationship` written under a prefix bound
 * to the package namespace was skipped, so the engine read another main part
 * than Word opens). `unread` counts the elements named `Relationship` that
 * are not one (another namespace, or no Id, Type or Target).
 */
export function readRelationships(
  xml: string,
  maxDepth = DEFAULT_LIMITS.depth,
): { relationships: Relationship[]; unread: number } {
  // a part with no relationships may be absent, or empty: neither is damage
  if (!xml.trim()) return { relationships: [], unread: 0 };
  const part = new XmlText(xml, ['*:Relationships', '*:Relationship'], maxDepth);
  const root = part.root();
  if (
    !root ||
    !part.matches(root, '*:Relationships') ||
    namespaceOf(part, root, []) !== PACKAGE_RELATIONSHIPS
  )
    return { relationships: [], unread: 0 };
  const relationships: Relationship[] = [];
  let unread = 0;
  for (const element of part.childrenOf(root, '*:Relationship')) {
    const attributes = part.attributes(element);
    if (namespaceOf(part, element, [root]) !== PACKAGE_RELATIONSHIPS) {
      unread++;
      continue;
    }
    // one missing what a relationship needs is listed as written, and counted as unread
    if (
      attributes.Id === undefined ||
      attributes.Type === undefined ||
      attributes.Target === undefined
    )
      unread++;
    relationships.push({
      id: attributes.Id,
      type: attributes.Type,
      target: attributes.Target,
      mode: attributes.TargetMode,
    });
  }
  return { relationships, unread };
}

/** The namespace an element's name is in: its prefix's (or the default) binding, on it or the elements around it. */
function namespaceOf(part: XmlText, element: XmlElement, around: XmlElement[]): string | undefined {
  const colon = element.name.indexOf(':');
  const declaration = colon < 0 ? 'xmlns' : `xmlns:${element.name.slice(0, colon)}`;
  for (const one of [element, ...around.toReversed()]) {
    const bound = part.attributes(one)[declaration];
    if (bound !== undefined) return bound;
  }
  return undefined;
}
