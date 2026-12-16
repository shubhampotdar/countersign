/**
 * Relationships parts, read the one way every reader reads them: the root
 * relationships (common/main-part.ts) and every part's own (xlsx/package.ts,
 * which re-exports these).
 */
import { DEFAULT_LIMITS } from './limits';
import { XmlText } from './xml-edit';

export interface Relationship {
  id: string;
  type: string;
  target: string;
  mode?: string;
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
