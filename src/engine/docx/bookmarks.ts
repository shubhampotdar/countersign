/**
 * Bookmarks in the merged document (the sixteenth review, should 2). A
 * bookmark is a name for a place: Word reads one place per name, whatever
 * its case, and one bookmark per id. Both sides adding a bookmark "Clause",
 * each written with id 1, gave a document holding two: the draft's REF
 * Clause would resolve to Main's paragraph, and Word repairs the ids. Now a
 * name both sides added is asked (one side's bookmark stays, the other's
 * markers go), and each bookmark gets an id of its own when written.
 */
import type { Element } from '@xmldom/xmldom';
import type { ConflictLog } from '../common/conflicts';
import type { MergeConflict } from '../types';
import type { DocOrigin } from './merge';
import type { DocBlock, DocModel } from './parse';

type Side = 'main' | 'branch';

/** The bookmark names (as written) of a block's elements, in order; none for a block without. */
export function bookmarkNames(group: Element[]): string[] {
  const out: string[] = [];
  for (const element of group) {
    const own = element.nodeName === 'w:bookmarkStart' ? [element] : [];
    for (const start of [...own, ...Array.from(element.getElementsByTagName('w:bookmarkStart'))]) {
      const name = start.getAttribute('w:name');
      if (name) out.push(name);
    }
  }
  return out;
}

const shortText = (block: DocBlock | undefined): string => {
  const text = (block?.text ?? '').replace(/\s+/g, ' ').trim();
  return text.length > 40 ? `${text.slice(0, 39)}…` : text || '(empty)';
};

/**
 * Names both sides' merged blocks hold, one side's blocks and the other's:
 * each asked, Main's kept unless decided. Returns, for each merged block,
 * the names whose markers the writer leaves out.
 */
/** Where a document holds a bookmark name: the text of each paragraph holding it, in order. */
function placingOf(model: DocModel, key: string): string {
  const texts: string[] = [];
  for (const block of model.blocks)
    if (block.bookmarks?.some((name) => name.toLowerCase() === key)) texts.push(block.text);
  return JSON.stringify(texts);
}

export function bookmarkClashes(
  origins: DocOrigin[],
  models: Record<'base' | Side, DocModel>,
  log: ConflictLog,
): Map<number, Set<string>> {
  const holders = new Map<string, { name: string; main: number[]; branch: number[] }>();
  for (const [i, origin] of origins.entries()) {
    const side: Side = origin.side === 'branch' ? 'branch' : 'main';
    for (const name of models[origin.side].blocks[origin.index]?.bookmarks ?? []) {
      const key = name.toLowerCase();
      const held = holders.get(key) ?? { name, main: [], branch: [] };
      if (!held[side].includes(i)) held[side].push(i);
      holders.set(key, held);
    }
  }
  const dropped = new Map<number, Set<string>>();
  for (const [key, held] of holders) {
    if (!held.main.length || !held.branch.length) continue;
    // a side that holds the name where the starting point did changed nothing of it: the other
    // side's placing stands, a paragraph it doubled included (the sweep's `p (doubled)`)
    const placing = (model: DocModel) => placingOf(model, key);
    const base = placing(models.base);
    if (placing(models.main) === base || placing(models.branch) === base) continue;
    const at = (side: Side) => {
      const origin = origins[held[side][0]];
      return shortText(models[origin.side].blocks[origin.index]);
    };
    const conflict: MergeConflict = {
      id: `item|bookmark|${key}`,
      kind: 'item',
      sheet: '',
      location: `bookmark ${held.name}`,
      label: held.name,
      description: `Main and this draft each have a bookmark named “${held.name}”, in different paragraphs. A document holds one place per bookmark name (Word ignores case), so cross-references to it can go to only one.`,
      main: { exists: true, text: `At “${at('main')}”` },
      branch: { exists: true, text: `At “${at('branch')}”` },
      options: [
        { key: 'main', label: `Keep Main’s bookmark “${held.name}”` },
        { key: 'branch', label: `Keep the draft’s bookmark “${held.name}”` },
      ],
      allowCustom: false,
    };
    const loser: Side = log.decide(conflict, 'main') === 'branch' ? 'main' : 'branch';
    for (const i of held[loser]) {
      const names = dropped.get(i) ?? new Set<string>();
      names.add(key);
      dropped.set(i, names);
    }
  }
  return dropped;
}

/** Leaves out of `elements` the bookmarks of these names (lower case), their starts and their ends. */
export function withoutBookmarks(
  elements: Element[],
  names: ReadonlySet<string> | undefined,
): void {
  if (!names?.size) return;
  const ids = new Set<string>();
  const remove = (tag: string, test: (element: Element) => boolean) => {
    for (const element of elements) {
      const found = Array.from(element.getElementsByTagName(tag)).filter(test);
      for (const one of found) one.parentNode?.removeChild(one);
    }
  };
  remove('w:bookmarkStart', (start) => {
    const gone = names.has((start.getAttribute('w:name') ?? '').toLowerCase());
    if (gone) ids.add(start.getAttribute('w:id') ?? '');
    return gone;
  });
  remove('w:bookmarkEnd', (end) => ids.has(end.getAttribute('w:id') ?? ''));
}

const ID = /\bw:id="([^"]*)"/;

/**
 * The document's XML with every bookmark's id its own: each start paired with
 * the next end of its id, first come first served, and an id already taken
 * given the next free number.
 */
export function uniqueBookmarkIds(xml: string): string {
  const tags = /<w:bookmark(Start|End)\b[^>]*>/g;
  const taken = new Set<string>();
  let next = 0;
  for (const match of xml.matchAll(tags)) {
    const id = ID.exec(match[0])?.[1];
    if (match[1] === 'Start' && id !== undefined && /^\d+$/.test(id))
      next = Math.max(next, Number(id) + 1);
  }
  const open = new Map<string, string[]>();
  let changed = false;
  const out = xml.replace(tags, (tag, kind: string) => {
    const id = ID.exec(tag)?.[1];
    if (id === undefined) return tag;
    if (kind === 'Start') {
      let own = id;
      if (taken.has(own)) {
        own = String(next++);
        changed = true;
      }
      taken.add(own);
      const queue = open.get(id) ?? [];
      queue.push(own);
      open.set(id, queue);
      return own === id ? tag : tag.replace(ID, `w:id="${own}"`);
    }
    const own = open.get(id)?.shift();
    if (own === undefined || own === id) return tag;
    changed = true;
    return tag.replace(ID, `w:id="${own}"`);
  });
  return changed ? out : xml;
}
