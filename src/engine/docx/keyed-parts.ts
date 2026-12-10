/**
 * A document's style definitions and lists merged item by item (review 7,
 * S7): a style by its id, a list by its number, the defaults whole. When
 * both sides changed the part, each item only the draft changed (added,
 * changed or removed) is carried into the merged part, and each both changed
 * differently keeps Main's and is named. A list the draft added under a
 * number Main also used for a new list of its own is one of those: its
 * paragraphs would show Main's list, so it is named, not renumbered.
 */
import { canonicalXml } from '../common/canonical-xml';

interface Item {
  /** the element's name, for where a new one goes */
  element: string;
  /** what a person calls it */
  label: string;
  text: string;
  /** where the element starts in its part */
  at: number;
  canonical: string;
}

interface Kind {
  /** the items: whole elements, never nested in one another */
  pattern: RegExp;
  key: (element: string, tag: string) => string | undefined;
  label: (element: string, tag: string, key: string) => string;
}

const attribute = (tag: string, name: string): string | undefined =>
  new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1];

const STYLES: Kind = {
  pattern: /<w:(docDefaults|latentStyles|style)\b([^>]*?)(?:\/>|>[\s\S]*?<\/w:\1>)/g,
  key: (element, tag) =>
    element === 'style' ? `style:${attribute(tag, 'w:styleId') ?? ''}` : element,
  label: (element, _tag, key) =>
    element === 'style'
      ? `the style “${key.slice('style:'.length)}”`
      : `the ${element === 'docDefaults' ? 'default formatting' : 'built-in styles’ settings'}`,
};

const NUMBERING: Kind = {
  pattern: /<w:(abstractNum|num|numPicBullet)\b([^>]*?)(?:\/>|>[\s\S]*?<\/w:\1>)/g,
  key: (element, tag) => {
    const id = attribute(tag, `w:${element}Id`);
    return id === undefined ? undefined : `${element}:${id}`;
  },
  label: (element, _tag, key) => {
    const id = key.slice(element.length + 1);
    if (element === 'num') return `the list numbered ${id}`;
    if (element === 'abstractNum') return `the list format numbered ${id}`;
    return `the picture bullet numbered ${id}`;
  },
};

function itemsOf(xml: string, kind: Kind): Map<string, Item> | null {
  const items = new Map<string, Item>();
  for (const match of xml.matchAll(kind.pattern)) {
    const key = kind.key(match[1], match[2]);
    if (key === undefined || items.has(key)) return null;
    items.set(key, {
      element: match[1],
      label: kind.label(match[1], match[2], key),
      text: match[0],
      at: match.index,
      canonical: canonicalXml(match[0].replace(/\s(?:w|w14):(?:rsid\w*)="[^"]*"/g, '')),
    });
  }
  return items;
}

/** The namespace prefixes an item's elements and attributes use. */
const prefixesOf = (text: string): Set<string> =>
  new Set([...text.matchAll(/[<\s]([A-Za-z][\w.-]*):[\w.-]+(?:[\s=/>])/g)].map((m) => m[1]));

/** The prefixes the part's root declares. */
const declared = (xml: string): Set<string> => {
  const root = /<w:(?:styles|numbering)\b[^>]*>/.exec(xml)?.[0] ?? '';
  return new Set([...root.matchAll(/\sxmlns:([\w.-]+)=/g)].map((m) => m[1]));
};

export interface KeyedMerge {
  /** the merged part, or undefined when nothing of the draft's could be carried */
  xml?: string;
  carried: string[];
  lost: string[];
}

/**
 * Styles (word/styles.xml) or lists (word/numbering.xml) merged item by item
 * into `result`, the part as written (Main's, with what the merged paragraphs
 * use). Null when the part cannot be read as items (two with one id).
 */
export function mergeKeyedPart(
  name: string,
  texts: { base: string; main: string; draft: string; result: string },
): KeyedMerge | null {
  const kind = /numbering\.xml$/i.test(name) ? NUMBERING : STYLES;
  const [base, main, draft, result] = [texts.base, texts.main, texts.draft, texts.result].map(
    (xml) => itemsOf(xml, kind),
  );
  if (!base || !main || !draft || !result) return null;
  const prefixes = declared(texts.result);
  // the result's items replaced (by key; '' removes one) and the items added after each kind's last:
  // put together in one pass, as a part may hold tens of thousands of styles
  const replaced = new Map<string, string>();
  const added = new Map<string, string[]>();
  const carried: string[] = [];
  const lost: string[] = [];
  for (const key of new Set([...base.keys(), ...draft.keys()])) {
    const [b, m, d, r] = [base, main, draft, result].map((items) => items.get(key));
    if (d?.canonical === b?.canonical || d?.canonical === m?.canonical) continue;
    const label = (d ?? b ?? m)?.label ?? key;
    if (m?.canonical !== b?.canonical) {
      lost.push(
        !b && m && d
          ? `The draft added ${label}, and Main added another under that number: Main’s is kept, and the draft’s paragraphs in it show Main’s.`
          : `The draft’s change to ${label}, which Main also changed: Main’s is kept.`,
      );
      continue;
    }
    // the part as written already differs from Main's here: the writer's, kept
    if (r?.canonical !== m?.canonical) {
      if (r?.canonical !== d?.canonical)
        lost.push(
          `The draft’s change to ${label} is not in the merged document: the merge changed Main’s.`,
        );
      continue;
    }
    if (!d) {
      if (r) replaced.set(key, '');
      carried.push(`the removal of ${label}`);
      continue;
    }
    const unknown = [...prefixesOf(d.text)].filter((prefix) => !prefixes.has(prefix));
    if (unknown.length) {
      lost.push(
        `The draft’s change to ${label} is not in the merged document (it uses markup Main’s part does not declare): Main’s is kept.`,
      );
      continue;
    }
    if (r) replaced.set(key, d.text);
    else added.set(d.element, [...(added.get(d.element) ?? []), d.text]);
    carried.push(label);
  }
  if (!carried.length) return { carried, lost };
  // a new item goes after the last of its kind, or before the part closes
  const lastOfKind = new Map<string, string>();
  for (const [key, item] of result) lastOfKind.set(item.element, key);
  const pieces: string[] = [];
  let from = 0;
  for (const [key, item] of result) {
    pieces.push(texts.result.slice(from, item.at), replaced.get(key) ?? item.text);
    from = item.at + item.text.length;
    if (lastOfKind.get(item.element) === key) {
      pieces.push(...(added.get(item.element) ?? []));
      added.delete(item.element);
    }
  }
  const close = texts.result.lastIndexOf('</w:');
  const at = Math.max(from, close);
  pieces.push(texts.result.slice(from, at), ...[...added.values()].flat(), texts.result.slice(at));
  return { xml: pieces.join(''), carried, lost };
}
