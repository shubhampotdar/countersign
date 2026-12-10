/**
 * A comment's text with its mentions (`@[name](id)`, `MENTION` in common.ts) shown as "@name".
 * Everything is put on the page as text: nothing in a comment is ever read as HTML. Only someone the
 * page knows is styled as a mention; a mention of anyone else (not a member, so not notified)
 * stays plain text, so it does not look like it reached them.
 */
import type { ReactElement } from 'react';
import { MENTION } from '../../../shared/api/common';
import { usePeople } from '../../people';

interface Part {
  text: string;
  /** the id mentioned, for a mention */
  id?: string;
  /** where the part starts in the text, which tells parts apart */
  at: number;
}

export function mentionParts(text: string): Part[] {
  const parts: Part[] = [];
  let from = 0;
  for (const match of text.matchAll(MENTION)) {
    const at = match.index;
    if (at > from) parts.push({ text: text.slice(from, at), at: from });
    parts.push({ text: `@${match[1]}`, id: match[2], at });
    from = at + match[0].length;
  }
  if (from < text.length) parts.push({ text: text.slice(from), at: from });
  return parts;
}

/** The text with each mention as "@name", for places that quote a comment as a plain string. */
export function mentionsAsText(text: string): string {
  return text.replaceAll(MENTION, (_, name: string) => `@${name}`);
}

export function MentionText({ text }: { text: string }): ReactElement {
  const personOf = usePeople();
  return (
    <>
      {mentionParts(text).map((part) =>
        part.id && personOf(part.id) ? (
          <span key={part.at} className="mention">
            {part.text}
          </span>
        ) : (
          <span key={part.at}>{part.text}</span>
        ),
      )}
    </>
  );
}

/**
 * What to say once a comment is posted: plainly "Comment added", or which of its mentions the
 * server notified nobody for (`notified`, from the stored comment), so nobody thinks they did.
 */
export function postedWords(what: string, text: string, notified: readonly string[]): string {
  const missed = [
    ...new Set(
      mentionParts(text).flatMap((part) =>
        part.id && !notified.includes(part.id) ? [part.text.slice(1)] : [],
      ),
    ),
  ];
  if (!missed.length) return what;
  const names =
    missed.length === 1 ? missed[0] : `${missed.slice(0, -1).join(', ')} and ${missed.at(-1)}`;
  return `${what}. ${names} ${missed.length === 1 ? 'was' : 'were'} not notified: only members of this workspace are.`;
}
