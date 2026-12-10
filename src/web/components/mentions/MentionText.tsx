/**
 * A comment's text with its mentions (`@[name](id)`, `MENTION` in common.ts) shown as "@name".
 * Everything is put on the page as text: nothing in a comment is ever read as HTML.
 */
import type { ReactElement } from 'react';
import { MENTION } from '../../../shared/api/common';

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
  return (
    <>
      {mentionParts(text).map((part) =>
        part.id ? (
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
