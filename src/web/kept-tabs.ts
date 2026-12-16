/**
 * What signing out would lose, asked of every tab of this browser. A tab's typed text is kept in
 * its own session storage, which no other tab can read, and a sign-out forgets it in every tab
 * (kept.ts): so before signing out, each open tab of the app is asked, on one broadcast channel,
 * what it keeps for the person, and the answers are counted with this tab's own. A place kept in
 * local storage is shared by every tab, so it is counted once, by its key and text.
 *
 * Tabs answer for as long as they are open; one that does not answer within ASK_FOR_MS (asleep,
 * or a browser without the channel) is not counted, which the dialog cannot know of.
 */
import { keptHereFor, workOf, type KeptWork } from './kept';

const CHANNEL = 'kept-work';
const ASK_FOR_MS = 250;

type Message =
  | { kind: 'ask'; id: string; person: string }
  | { kind: 'held'; id: string; places: [string, string][] };

function readMessage(data: unknown): Message | null {
  if (typeof data !== 'object' || data === null || !('kind' in data) || !('id' in data)) {
    return null;
  }
  if (typeof data.id !== 'string') return null;
  if (data.kind === 'ask' && 'person' in data && typeof data.person === 'string') {
    return { kind: 'ask', id: data.id, person: data.person };
  }
  if (data.kind === 'held' && 'places' in data && Array.isArray(data.places)) {
    const places = data.places.filter(
      (place): place is [string, string] =>
        Array.isArray(place) && typeof place[0] === 'string' && typeof place[1] === 'string',
    );
    return { kind: 'held', id: data.id, places };
  }
  return null;
}

const asked = new Map<string, (places: [string, string][]) => void>();

const channel = typeof BroadcastChannel === 'undefined' ? null : new BroadcastChannel(CHANNEL);
channel?.addEventListener('message', (event: MessageEvent<unknown>) => {
  const message = readMessage(event.data);
  if (message?.kind === 'ask') {
    // oxlint-disable-next-line unicorn/require-post-message-target-origin -- a BroadcastChannel reaches only this origin's tabs; it takes no target origin
    channel.postMessage({ kind: 'held', id: message.id, places: keptHereFor(message.person) });
  } else if (message?.kind === 'held') {
    asked.get(message.id)?.(message.places);
  }
});

/** The work kept for `person` in this tab and every other open tab of this browser. */
export function keptWorkEverywhere(person: string): Promise<KeptWork> {
  const seen = new Set(keptHereFor(person).map(([key, text]) => `${key}\n${text}`));
  const work = { drafts: 0, merges: 0, texts: 0, elsewhere: 0 };
  const count = (key: string, here: boolean): void => {
    const kind = workOf(key);
    if (kind === null) return;
    work[kind] += 1;
    if (!here) work.elsewhere += 1;
  };
  for (const place of seen) count(place.slice(0, place.indexOf('\n')), true);
  if (channel === null) return Promise.resolve(work);
  const id = `${Date.now()}-${Math.random()}`;
  asked.set(id, (places) => {
    for (const [key, text] of places) {
      const place = `${key}\n${text}`;
      if (seen.has(place)) continue;
      seen.add(place);
      count(key, false);
    }
  });
  // oxlint-disable-next-line unicorn/require-post-message-target-origin -- a BroadcastChannel reaches only this origin's tabs; it takes no target origin
  channel.postMessage({ kind: 'ask', id, person });
  return new Promise((resolve) => {
    setTimeout(() => {
      asked.delete(id);
      resolve(work);
    }, ASK_FOR_MS);
  });
}
