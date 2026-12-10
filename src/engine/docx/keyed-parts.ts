/**
 * A document's style definitions and lists merged item by item (review 7,
 * S7): a style by its id, a list by its number, the defaults whole. When
 * both sides changed the part, each item only the draft changed (added,
 * changed or removed) is carried into the merged part, and each both changed
 * differently keeps Main's and is named.
 *
 * Before that (review 8, items 6 and 10):
 *  - a list the draft added under a number Main also used for a new list of
 *    its own is renumbered in the draft, with every reference to it, so both
 *    lists are in the merged document (`renumberDraftLists`);
 *  - a style or list the merged document uses is defined in it, whichever
 *    side removed it: use beats deletion (`withUsedDefinitions`).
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
    else {
      const same = added.get(d.element);
      if (same) same.push(d.text);
      else added.set(d.element, [d.text]);
    }
    carried.push(label);
  }
  if (!carried.length) return { carried, lost };
  return { xml: rewritten(texts.result, result, replaced, added), carried, lost };
}

/**
 * A part with items replaced (by key; '' removes one) and items added: each
 * new one after the last of its kind; a list format with none of its kind
 * before the first list (the schema's order), anything else before the part
 * closes. One pass, as a part may hold tens of thousands of styles.
 */
function rewritten(
  xml: string,
  items: Map<string, Item>,
  replaced: Map<string, string>,
  added: Map<string, string[]>,
): string {
  const lastOfKind = new Map<string, string>();
  for (const [key, item] of items) lastOfKind.set(item.element, key);
  const pieces: string[] = [];
  let from = 0;
  for (const [key, item] of items) {
    pieces.push(xml.slice(from, item.at));
    if (item.element === 'num' && added.has('abstractNum') && !lastOfKind.has('abstractNum')) {
      pieces.push(...(added.get('abstractNum') ?? []));
      added.delete('abstractNum');
    }
    pieces.push(replaced.get(key) ?? item.text);
    from = item.at + item.text.length;
    if (lastOfKind.get(item.element) === key) {
      pieces.push(...(added.get(item.element) ?? []));
      added.delete(item.element);
    }
  }
  const close = xml.lastIndexOf('</w:');
  const at = Math.max(from, close);
  pieces.push(xml.slice(from, at), ...[...added.values()].flat(), xml.slice(at));
  return pieces.join('');
}

/** A list number used in a paragraph, a style or a level: `<w:numId w:val="7"/>`. */
const NUM_REFERENCE = /(<w:numId\b[^>]*?\bw:val=")(\d+)(")/g;
/** A style a paragraph, run or table uses. */
const STYLE_REFERENCE = /<w:(?:pStyle|rStyle|tblStyle)\b[^>]*?\bw:val="([^"]*)"/g;
/** A style a style or a list format names: what it is based on, follows with, links to. */
const STYLE_LINK = /<w:(?:basedOn|next|link|styleLink|numStyleLink)\b[^>]*?\bw:val="([^"]*)"/g;
const ABSTRACT_REFERENCE = /(<w:abstractNumId\b[^>]*?\bw:val=")(\d+)(")/g;

/** The parts that refer to lists by number. */
export const LIST_USERS =
  /^word\/(document|header\d*|footer\d*|footnotes|endnotes|comments|styles|numbering)\.xml$/i;

export interface ListRenumbering {
  /** the draft's list numbers to change, old to new */
  nums: Map<string, string>;
  /** the draft's list format numbers to change, old to new */
  abstracts: Map<string, string>;
}

/**
 * The draft's new lists and list formats under a number Main also used for a
 * new one of its own, each given the next number free on every side. Null
 * when there are none.
 */
export function listRenumbering(texts: {
  base?: string;
  main?: string;
  draft?: string;
}): ListRenumbering | null {
  if (!texts.draft || !texts.main) return null;
  const [base, main, draft] = [texts.base ?? '', texts.main, texts.draft].map(
    (xml) => itemsOf(xml, NUMBERING) ?? new Map<string, Item>(),
  );
  const ids = (element: string) =>
    [base, main, draft].flatMap((items) =>
      [...items.keys()]
        .filter((key) => key.startsWith(`${element}:`))
        .map((key) => Number(key.slice(element.length + 1)))
        .filter(Number.isFinite),
    );
  const clashing = (key: string, canonical: string) =>
    !base.has(key) && main.has(key) && main.get(key)?.canonical !== canonical;
  let nextAbstract = Math.max(-1, ...ids('abstractNum')) + 1;
  let nextNum = Math.max(0, ...ids('num')) + 1;
  const abstracts = new Map<string, string>();
  for (const [key, item] of draft)
    if (item.element === 'abstractNum' && clashing(key, item.canonical))
      abstracts.set(key.slice('abstractNum:'.length), String(nextAbstract++));
  const nums = new Map<string, string>();
  for (const [key, item] of draft) {
    if (item.element !== 'num') continue;
    const remapped = canonicalXml(
      item.text
        .replace(ABSTRACT_REFERENCE, (all, a, id, z) =>
          abstracts.has(id) ? `${a}${abstracts.get(id)}${z}` : all,
        )
        .replace(/\s(?:w|w14):(?:rsid\w*)="[^"]*"/g, ''),
    );
    if (clashing(key, remapped)) nums.set(key.slice('num:'.length), String(nextNum++));
  }
  return nums.size || abstracts.size ? { nums, abstracts } : null;
}

/** A draft part with its lists renumbered (`listRenumbering`): the references, and in the numbering part the definitions. */
export function renumbered(name: string, xml: string, change: ListRenumbering): string {
  const num = (all: string, a: string, id: string, z: string) =>
    change.nums.has(id) ? `${a}${change.nums.get(id)}${z}` : all;
  let out = xml.replace(NUM_REFERENCE, num);
  if (/numbering\.xml$/i.test(name))
    out = out
      .replace(/(<w:num\b[^>]*?\bw:numId=")(\d+)(")/g, num)
      .replace(/(<w:abstractNum\b[^>]*?\bw:abstractNumId=")(\d+)(")/g, (all, a, id, z) =>
        change.abstracts.has(id) ? `${a}${change.abstracts.get(id)}${z}` : all,
      )
      .replace(ABSTRACT_REFERENCE, (all, a, id, z) =>
        change.abstracts.has(id) ? `${a}${change.abstracts.get(id)}${z}` : all,
      );
  return out;
}

/** The items as the part has them: the ones just added are not in it yet. */
const inPart = (items: Map<string, Item>) => new Map([...items].filter(([, item]) => item.at >= 0));

export interface UsedDefinitions {
  /** the parts changed: styles and lists given the definitions they lacked */
  styles?: string;
  numbering?: string;
  carried: string[];
  lost: string[];
}

/** The styles and lists texts name directly. */
function usedBy(texts: string[]): Set<string> {
  const keys = new Set<string>();
  for (const text of texts) {
    for (const match of text.matchAll(STYLE_REFERENCE)) keys.add(`style:${match[1]}`);
    for (const match of text.matchAll(STYLE_LINK)) keys.add(`style:${match[1]}`);
    for (const match of text.matchAll(NUM_REFERENCE))
      if (match[2] !== '0') keys.add(`num:${match[2]}`);
    for (const match of text.matchAll(ABSTRACT_REFERENCE)) keys.add(`abstractNum:${match[2]}`);
  }
  return keys;
}

/** A side of a merge, for `withUsedDefinitions`: its parts that use styles and lists, and its definitions. */
export interface DefinitionSide {
  /** "The draft" or "Main", as a sentence starts */
  name: string;
  uses: string[];
  styles?: string;
  numbering?: string;
}

/**
 * Use beats deletion: every style and list the written document uses (its
 * body, headers, footers, notes and comments, and the styles and lists those
 * name in turn) is defined in it, taken from the draft, Base or Main, the
 * first that has it, when a side removed it.
 *
 * A side that removed a definition its own document still uses made a change
 * the merged document cannot hold: it is named in `lost`. One that removed
 * the definition and its uses, kept because the other side uses it, is said
 * in `carried`: the other side's use is the change carried.
 */
export function withUsedDefinitions(
  written: { uses: string[]; styles?: string; numbering?: string },
  sources: Array<{ styles?: string; numbering?: string }>,
  sides: { base?: { styles?: string; numbering?: string }; removers?: DefinitionSide[] } = {},
): UsedDefinitions {
  const carried: string[] = [];
  const lost: string[] = [];
  const styleItems = written.styles !== undefined ? itemsOf(written.styles, STYLES) : null;
  const numberingItems =
    written.numbering !== undefined ? itemsOf(written.numbering, NUMBERING) : null;
  const sourceItems = sources.map((source) => ({
    styles: source.styles !== undefined ? itemsOf(source.styles, STYLES) : null,
    numbering: source.numbering !== undefined ? itemsOf(source.numbering, NUMBERING) : null,
  }));
  const added = { styles: new Map<string, string[]>(), numbering: new Map<string, string[]>() };
  const queue: string[] = [];
  const seen = new Set<string>();
  const need = (key: string) => {
    if (seen.has(key)) return;
    seen.add(key);
    queue.push(key);
  };
  const usesIn = (text: string) => {
    for (const match of text.matchAll(STYLE_REFERENCE)) need(`style:${match[1]}`);
    for (const match of text.matchAll(STYLE_LINK)) need(`style:${match[1]}`);
    for (const match of text.matchAll(NUM_REFERENCE)) if (match[2] !== '0') need(`num:${match[2]}`);
    for (const match of text.matchAll(ABSTRACT_REFERENCE)) need(`abstractNum:${match[2]}`);
  };
  for (const text of written.uses) usesIn(text);
  // what each side's own document uses directly, and what the starting point defines
  const baseItems = {
    styles: sides.base?.styles !== undefined ? itemsOf(sides.base.styles, STYLES) : null,
    numbering:
      sides.base?.numbering !== undefined ? itemsOf(sides.base.numbering, NUMBERING) : null,
  };
  // a side's own uses: its text, and its styles and lists, which name one another
  const removers = (sides.removers ?? []).map((side) => ({
    name: side.name,
    uses: usedBy([...side.uses, side.styles ?? '', side.numbering ?? '']),
    styles: side.styles !== undefined ? itemsOf(side.styles, STYLES) : null,
    numbering: side.numbering !== undefined ? itemsOf(side.numbering, NUMBERING) : null,
  }));
  for (let key = queue.pop(); key !== undefined; key = queue.pop()) {
    const part = key.startsWith('style:') ? 'styles' : 'numbering';
    const items = part === 'styles' ? styleItems : numberingItems;
    if (!items) continue;
    const have = items.get(key);
    if (have) {
      usesIn(have.text);
      continue;
    }
    const found = sourceItems.map((source) => source[part]?.get(key)).find(Boolean);
    // a style Word knows without a definition (Normal and the like) or a number nobody defines
    if (!found) continue;
    const xml = part === 'styles' ? written.styles : written.numbering;
    const unknown = [...prefixesOf(found.text)].filter(
      (prefix) => !declared(xml ?? '').has(prefix),
    );
    if (unknown.length) {
      lost.push(
        `${found.label[0].toUpperCase()}${found.label.slice(1)}, which the merged document uses, is not defined in it (it uses markup Main’s part does not declare).`,
      );
      continue;
    }
    items.set(key, { ...found, at: -1 });
    const list = added[part];
    const same = list.get(found.element);
    if (same) same.push(found.text);
    else list.set(found.element, [found.text]);
    // a side that removed it while its own document still uses it: that removal is not held
    const unheld = removers.filter(
      (side) =>
        baseItems[part]?.has(key) && side[part] && !side[part]?.has(key) && side.uses.has(key),
    );
    for (const side of unheld)
      lost.push(
        `${side.name}’s removal of ${found.label} is not in the merged document: its own document still uses it, so it stays defined.`,
      );
    if (!unheld.length)
      carried.push(`${found.label}, which the merged document uses (a side removed it)`);
    usesIn(found.text);
  }
  const out: UsedDefinitions = { carried, lost };
  if (added.styles.size && styleItems && written.styles !== undefined)
    out.styles = rewritten(written.styles, inPart(styleItems), new Map(), added.styles);
  if (added.numbering.size && numberingItems && written.numbering !== undefined)
    out.numbering = rewritten(
      written.numbering,
      inPart(numberingItems),
      new Map(),
      added.numbering,
    );
  return out;
}
