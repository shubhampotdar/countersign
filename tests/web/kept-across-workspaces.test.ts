// @vitest-environment jsdom
/**
 * The same person in two workspaces: what they typed in one is never offered in the other. Every
 * kept key names the server-wide id of what it is about (a request, a thread, a draft, a file, a
 * workspace), so two workspaces cannot share one; only the pause the server asked for has no id,
 * because the server keeps it per person, whichever workspace it is in.
 */
import { afterEach, beforeEach, expect, it } from 'vitest';
import { KEPT, keepFor, readKept, writeKept } from '../../src/web/kept';
import { freshTab } from './storage-modes';

const KEYS_FOR = (id: number): string[] => [
  KEPT.comment(id, null),
  KEPT.reply(id),
  KEPT.review(id),
  KEPT.askReviewTitle(id),
  KEPT.askReviewDescription(id),
  KEPT.editor(id),
  KEPT.attempt(id),
  KEPT.keyed('merge', id),
  KEPT.keyed('upload', id),
  KEPT.keyed('add-file', id),
  KEPT.keyed('place', id),
  KEPT.placedCopy(id),
  KEPT.decisions(id),
];

beforeEach(() => {
  freshTab();
  keepFor('priya');
});
afterEach(() => freshTab());

it('names a different key for everything about another id', () => {
  const one = KEYS_FOR(1);
  const two = KEYS_FOR(2);
  expect(one.filter((key) => two.includes(key))).toEqual([]);
  // a new kind of kept text fails here until it is in the list above
  expect(Object.keys(KEPT).toSorted()).toEqual([
    'askReviewDescription',
    'askReviewTitle',
    'attempt',
    'comment',
    'decisions',
    'editor',
    'keyed',
    'pause',
    'placedCopy',
    'reply',
    'review',
  ]);
});

it('does not offer in workspace 2 a new file’s attempt typed in workspace 1', () => {
  writeKept(KEPT.keyed('add-file', 1), 'attempt in workspace 1');
  expect(readKept(KEPT.keyed('add-file', 2))).toBe('');
  expect(readKept(KEPT.keyed('add-file', 1))).toBe('attempt in workspace 1');
});
