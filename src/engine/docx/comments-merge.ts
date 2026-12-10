/**
 * A document's comments, merged three ways comment by comment. The body's
 * merge carries each paragraph with the comment marks in it (the range and
 * the reference, by the comment's id); the comments themselves live in
 * word/comments.xml, and Word 2013 and later keep more about each in
 * commentsExtended.xml (replies, done), commentsIds.xml and
 * commentsExtensible.xml (durable ids), and people.xml (authors). Comparing
 * those parts whole named every comment the draft added as lost, and left
 * the merged body pointing at comments it did not have.
 *
 * For word/comments.xml:
 *  - a comment the draft added (an id neither base nor Main has) is added
 *    when the merged body marks it; one the draft added whose marks did not
 *    arrive is named;
 *  - a comment only the draft changed takes the draft's; one both changed
 *    differently keeps Main's and is named;
 *  - a comment the draft deleted goes when the merged body no longer marks it
 *    (a draft without the part deleted them all);
 *  - an id both added, differently, is named (Main's kept).
 * The other comment parts take each entry the draft added (by its paraId,
 * durable id, or author) that Main lacks. A part the draft added that Main
 * does not have is added whole, with its relationship and content type.
 */
import type { Package } from '../common/archive';
import { canonicalXml } from '../common/canonical-xml';

const COMMENTS = 'word/comments.xml';
const DOCUMENT_RELS = 'word/_rels/document.xml.rels';
const CONTENT_TYPES = '[Content_Types].xml';

/** The comment parts besides comments.xml: each entry's element and the attribute that keys it. */
const SIDE_PARTS: Array<{ part: RegExp; entry: string; key: string }> = [
  { part: /^word\/commentsExtended\.xml$/i, entry: 'commentEx', key: 'paraId' },
  { part: /^word\/commentsIds\.xml$/i, entry: 'commentId', key: 'paraId' },
  { part: /^word\/commentsExtensible\.xml$/i, entry: 'commentExtensible', key: 'durableId' },
  { part: /^word\/people\.xml$/i, entry: 'person', key: 'author' },
];

/** The parts this merge handles: comments.xml, its relationships, and the side parts. */
export const COMMENT_PARTS =
  /^word\/(comments(Extended|Ids|Extensible)?\.xml|people\.xml|_rels\/comments\.xml\.rels)$/i;

const UTF8 = new TextDecoder();

const textOf = (pkg: Package, name: string): string | undefined => {
  const bytes = pkg.content(name);
  return bytes && UTF8.decode(bytes).replace(/^﻿/, '');
};

/** Elements `local` (any prefix) in `xml`, whole, keyed by `attribute` (any prefix). */
function entries(xml: string, local: string, attribute: string): Map<string, string> {
  const out = new Map<string, string>();
  const element = new RegExp(
    `<(\\w+:)?${local}\\b[^>]*?(?:/>|>[\\s\\S]*?</(?:\\w+:)?${local}>)`,
    'g',
  );
  const key = new RegExp(`\\s(?:\\w+:)?${attribute}="([^"]*)"`);
  for (const match of xml.matchAll(element)) {
    const open = /^<[^>]*>/.exec(match[0])?.[0] ?? '';
    const value = key.exec(open)?.[1];
    if (value !== undefined && !out.has(value)) out.set(value, match[0]);
  }
  return out;
}

/** The comment ids a part marks: ranges and references. */
function markedIds(xml: string): Set<string> {
  const out = new Set<string>();
  for (const match of xml.matchAll(
    /<(?:\w+:)?(?:commentReference|commentRangeStart|commentRangeEnd)\b[^>]*\s(?:\w+:)?id="([^"]*)"/g,
  ))
    out.add(match[1]);
  return out;
}

/** The comment ids marked anywhere in the merged document: its body, headers, footers and notes. */
function markedInResult(result: Package): Set<string> {
  const out = new Set<string>();
  for (const name of result.names)
    if (/^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/i.test(name))
      for (const id of markedIds(textOf(result, name) ?? '')) out.add(id);
  return out;
}

const same = (a: string | undefined, b: string | undefined): boolean =>
  a === b || (a !== undefined && b !== undefined && canonicalXml(a) === canonicalXml(b));

/** `xml` with the namespace declarations on `from`'s root it lacks added to its root. */
function withNamespacesOf(xml: string, from: string): string {
  const root = /<(?!\?)[^>]*>/.exec(xml);
  const fromRoot = /<(?!\?)[^>]*>/.exec(from)?.[0] ?? '';
  if (!root) return xml;
  let open = root[0];
  for (const match of fromRoot.matchAll(/\sxmlns:(\w+)="([^"]*)"/g))
    if (!open.includes(`xmlns:${match[1]}=`))
      open = open.replace(/\s*(\/?)>$/, ` xmlns:${match[1]}="${match[2]}"$1>`);
  const ignorable = /\smc:Ignorable="([^"]*)"/.exec(fromRoot)?.[1];
  if (ignorable && !open.includes('mc:Ignorable='))
    open = open.replace(/\s*(\/?)>$/, ` mc:Ignorable="${ignorable}"$1>`);
  return xml.slice(0, root.index) + open + xml.slice(root.index + root[0].length);
}

/** `xml` with `added` put before the root's end tag. */
function appended(xml: string, added: string[]): string {
  if (!added.length) return xml;
  const end = xml.lastIndexOf('</');
  return end < 0 ? xml : xml.slice(0, end) + added.join('') + xml.slice(end);
}

export interface CommentsOutcome {
  /** parts to write, by name */
  parts: Map<string, string>;
  /** the document's relationships, when a part was added */
  rels?: string;
  /** the content types, when a part was added */
  contentTypes?: string;
}

/** The draft's relationship to `part` from the document, and its content type, copied into the result's. */
function addPart(
  part: string,
  draft: Package,
  rels: string,
  contentTypes: string,
): { rels: string; contentTypes: string } | null {
  const target = part.replace(/^word\//, '');
  const draftRels = textOf(draft, DOCUMENT_RELS) ?? '';
  const relationship = new RegExp(
    `<(?:\\w+:)?Relationship\\b[^>]*\\sTarget="/?(?:word/)?${target.replace(/\./g, '\\.')}"[^>]*>`,
    'i',
  ).exec(draftRels)?.[0];
  const type = /\sType="([^"]*)"/.exec(relationship ?? '')?.[1];
  const override = new RegExp(
    `<(?:\\w+:)?Override\\b[^>]*\\sPartName="/${part.replace(/\./g, '\\.')}"[^>]*>`,
    'i',
  ).exec(textOf(draft, CONTENT_TYPES) ?? '')?.[0];
  if (!type || !override) return null;
  // a document with no relationships yet gets the part's list
  let nextRels = rels.trim()
    ? rels
    : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
  if (!new RegExp(`\\sTarget="/?(?:word/)?${target.replace(/\./g, '\\.')}"`, 'i').test(nextRels)) {
    const used = new Set([...nextRels.matchAll(/\sId="([^"]*)"/g)].map((match) => match[1]));
    let id = 'rIdComments';
    for (let n = 2; used.has(id); n++) id = `rIdComments${n}`;
    nextRels = appended(nextRels, [`<Relationship Id="${id}" Type="${type}" Target="${target}"/>`]);
  }
  const nextTypes = contentTypes.includes(`PartName="/${part}"`)
    ? contentTypes
    : appended(contentTypes, [override.replace(/\s*\/?>$/, '/>')]);
  return { rels: nextRels, contentTypes: nextTypes };
}

/** The comments merged; what was not is pushed on `lost`, what was on `carried`. */
export function mergeComments(input: {
  base: Package;
  main: Package;
  draft: Package;
  result: Package;
  /** the document's relationships as the result will have them */
  rels: string;
  lost: string[];
  carried: string[];
}): CommentsOutcome {
  const { base, main, draft, result, lost, carried } = input;
  const parts = new Map<string, string>();
  let rels = input.rels;
  let contentTypes = textOf(result, CONTENT_TYPES) ?? '';
  let added = false;
  const marked = markedInResult(result);
  const [b, m] = [textOf(base, COMMENTS), textOf(main, COMMENTS)];
  // a draft that removed the part deleted every comment in it
  const d = textOf(draft, COMMENTS) ?? (b === undefined ? undefined : '');
  /** the merged document's comments, for the side parts */
  const resultComments = (): string => parts.get(COMMENTS) ?? textOf(result, COMMENTS) ?? '';
  comments: if (d !== undefined && !same(d, b) && !same(d, m)) {
    const draftComments = entries(d, 'comment', 'id');
    if (m === undefined) {
      // the draft added comments to a document that had none (or Main deleted them all)
      if (b !== undefined) {
        lost.push('The draft’s change to the comments, which Main deleted: Main’s is kept.');
        return { parts };
      }
      const wanted = [...draftComments.keys()].filter((id) => marked.has(id));
      if (!wanted.length) {
        lost.push(
          'The comments the draft added are not in the merged document: the paragraphs they are on are not.',
        );
        return { parts };
      }
      const placed = addPart(COMMENTS, draft, rels, contentTypes);
      if (!placed || draft.has('word/_rels/comments.xml.rels')) {
        lost.push(
          'The comments the draft added are not in the merged document (what they link to could not be carried).',
        );
        return { parts };
      }
      ({ rels, contentTypes } = placed);
      parts.set(COMMENTS, d);
      added = true;
      carried.push(
        `${wanted.length === 1 ? 'a comment' : `${wanted.length} comments`} the draft added`,
      );
    } else {
      const baseComments =
        b === undefined ? new Map<string, string>() : entries(b, 'comment', 'id');
      const mainComments = entries(m, 'comment', 'id');
      let text = m;
      const appendedComments: string[] = [];
      let count = 0;
      // what the draft's comments link to must be Main's
      const sameLinks =
        (textOf(main, 'word/_rels/comments.xml.rels') ?? '') ===
        (textOf(draft, 'word/_rels/comments.xml.rels') ?? '');
      for (const [id, comment] of draftComments) {
        const [was, now] = [baseComments.get(id), mainComments.get(id)];
        if (same(comment, was) || same(comment, now)) continue;
        const linked = /\br:(id|embed)="/.test(comment) && !sameLinks;
        if (was === undefined && now === undefined) {
          if (!marked.has(id)) {
            lost.push(
              `The comment ${id} the draft added is not in the merged document: the paragraph it is on is not.`,
            );
            continue;
          }
          if (linked) {
            lost.push(
              `The comment ${id} the draft added is not in the merged document (what it links to could not be carried).`,
            );
            continue;
          }
          appendedComments.push(comment);
          count++;
          continue;
        }
        if (was === undefined || (now !== undefined && !same(now, was))) {
          lost.push(
            `The draft’s change to the comment ${id}, which Main ${was === undefined ? 'also added' : 'also changed'}: Main’s is kept.`,
          );
          continue;
        }
        if (now === undefined) continue; // Main deleted it: Main's
        if (linked) {
          lost.push(
            `The draft’s change to the comment ${id} is not in the merged document (what it links to differs): Main’s is kept.`,
          );
          continue;
        }
        text = text.replace(now, comment);
        count++;
      }
      // comments the draft deleted, which the merged document no longer marks
      for (const [id, comment] of baseComments)
        if (!draftComments.has(id) && !marked.has(id)) {
          const now = mainComments.get(id);
          if (now !== undefined && same(now, comment)) {
            text = text.replace(now, '');
            count++;
          }
        }
      if (!count) break comments;
      text = appended(withNamespacesOf(text, d), appendedComments);
      parts.set(COMMENTS, text);
      carried.push('the draft’s changes to the comments');
    }
  }
  // the side parts: what the draft added, keyed, for the comments the result has
  const keptParaIds = new Set<string>();
  for (const comment of entries(resultComments(), 'comment', 'id').values())
    for (const match of comment.matchAll(/\s(?:\w+:)?paraId="([^"]*)"/g)) keptParaIds.add(match[1]);
  for (const { part, entry, key } of SIDE_PARTS) {
    const name = [...draft.names].find((candidate) => part.test(candidate));
    if (!name) continue;
    const draftText = textOf(draft, name) ?? '';
    const mainText = textOf(main, name);
    if (mainText === undefined) {
      // no comments in the merged document: nothing for the part to be about
      if (!added && !main.has(COMMENTS)) continue;
      if (!added && main.has(COMMENTS)) {
        // Main has comments but not this part: carrying the draft's would leave Main's comments out of it
        lost.push(
          `The draft’s ${name.replace(/^word\//, '')} is not in the merged document: Main’s comments are not in it.`,
        );
        continue;
      }
      const placed = addPart(name, draft, rels, contentTypes);
      if (!placed) continue;
      ({ rels, contentTypes } = placed);
      parts.set(name, draftText);
      added = true;
      continue;
    }
    // entry by entry, three ways
    const baseEntries = entries(textOf(base, name) ?? '', entry, key);
    const mainEntries = entries(mainText, entry, key);
    const draftEntries = entries(draftText, entry, key);
    let text = mainText;
    const more: string[] = [];
    const label = name.replace(/^word\//, '');
    for (const value of new Set([...baseEntries.keys(), ...draftEntries.keys()])) {
      const [was, now, theirs] = [
        baseEntries.get(value),
        mainEntries.get(value),
        draftEntries.get(value),
      ];
      if (same(theirs, was) || same(theirs, now)) continue;
      if (was !== undefined && now !== undefined && !same(now, was)) {
        lost.push(
          `The draft’s change to ${value} in ${label}, which Main also changed: Main’s is kept.`,
        );
        continue;
      }
      if (theirs === undefined) {
        // the draft removed it: it goes, as Main left it
        if (now !== undefined) text = text.replace(now, '');
        continue;
      }
      if (was === undefined) {
        if (now !== undefined) {
          lost.push(`The draft’s ${value} in ${label}, which Main also added: Main’s is kept.`);
          continue;
        }
        if (key === 'paraId' && !keptParaIds.has(value)) {
          lost.push(
            `The draft’s ${value} in ${label} is not in the merged document: the comment it is about is not.`,
          );
          continue;
        }
        more.push(theirs);
        continue;
      }
      if (now === undefined) continue; // Main removed it
      text = text.replace(now, theirs);
    }
    text = appended(text, more);
    if (text !== mainText) {
      parts.set(name, withNamespacesOf(text, draftText));
      carried.push(`the draft’s changes to ${label}`);
    }
  }
  return added ? { parts, rels, contentTypes } : { parts };
}
