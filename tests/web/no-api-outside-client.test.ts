/**
 * Nothing leaves the app for the API except through client.ts, which says which person the tab
 * acts as and checks whom each answer is for. A plain link, image, form or new window would skip
 * both: a tab left behind by a sign-in elsewhere would fetch, or download, as the new person.
 */
import { readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';

/** Each way a page could reach the server without client.ts. */
const WAYS: [string, RegExp][] = [
  ['fetch', /\bfetch\s*\(/],
  ['XMLHttpRequest', /\bXMLHttpRequest\b/],
  ['sendBeacon', /\bsendBeacon\b/],
  ['EventSource', /\bEventSource\b/],
  ['WebSocket', /\bWebSocket\b/],
  ['window.open', /\bwindow\.open\b/],
  ['a location set by hand', /\blocation\.(href\s*=|assign\(|replace\()/],
  ['an address of the API (href, src, action, …)', /['"`]\/api\b/],
  ['a link made from an endpoint', /\b(hrefOf|downloadUrl)\b/],
];

function filesUnder(dir: string): string[] {
  return readdirSync(dir, { withFileTypes: true }).flatMap((entry) => {
    const at = path.join(dir, entry.name);
    if (entry.isDirectory()) return filesUnder(at);
    return /\.(ts|tsx|html)$/.test(entry.name) ? [at] : [];
  });
}

const CLIENT = path.join('src', 'web', 'api', 'client.ts');
const FILES = filesUnder('src/web').filter((file) => path.normalize(file) !== CLIENT);

describe('the API is reached through client.ts only', () => {
  it('finds the app’s files', () => {
    expect(FILES.length).toBeGreaterThan(100);
  });

  it.each(WAYS)('no %s', (_way, pattern) => {
    expect(FILES.filter((file) => pattern.test(readFileSync(file, 'utf8')))).toEqual([]);
  });
});
