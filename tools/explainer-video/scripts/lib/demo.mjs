/**
 * Acting as one of the demo's sample people. The demo has no passwords: POST /api/demo/sign-in with a
 * person's id starts a session as them, carried by the session cookie. Calls from this tool send that
 * cookie; pages in Chrome sign in from the page itself, so the browser keeps the cookie.
 */
import { BASE } from './config.mjs';

const COOKIE = 'countersign_session';
const sessions = new Map();
const SIGN_IN_TRIES = 5;

/** The Cookie header that acts as `user`, signing in once per person. */
export async function cookieFor(user) {
  const known = sessions.get(user);
  if (known) return known;
  const r = await fetch(`${BASE}/api/demo/sign-in`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ userId: user }),
  });
  if (!r.ok) throw new Error(`signing in as ${user}: ${r.status} ${await r.text()}`);
  const set = r.headers.getSetCookie().find((c) => c.startsWith(`${COOKIE}=`));
  if (!set) throw new Error(`signing in as ${user} set no session cookie`);
  const cookie = set.split(';')[0];
  sessions.set(user, cookie);
  return cookie;
}

/**
 * In a page of the app: become `user`, as the demo's person menu does. The app may still be starting
 * a demo session of its own as the page loads, and whichever lands last wins, so this waits for the
 * page to go quiet, then signs in until /api/me answers as `user`.
 */
export async function actInPage(page, user) {
  try {
    await page.waitForNetworkIdle({ idleTime: 250, timeout: 8_000 });
  } catch {
    // a long poll keeps the network busy; checking who is signed in below is what counts
  }
  for (let tries = 1; ; tries++) {
    const now = await page.evaluate(async (u) => {
      const r = await fetch('/api/demo/sign-in', {
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify({ userId: u }),
      });
      if (r.status !== 200) return { status: r.status };
      const me = await fetch('/api/me').then((m) => m.json());
      return { status: 200, id: me.id };
    }, user);
    if (now.status !== 200) throw new Error(`signing in as ${user} in the page: ${now.status}`);
    if (now.id === user) return;
    if (tries >= SIGN_IN_TRIES)
      throw new Error(`signed in as ${user}, but the app answers as ${now.id}`);
    await new Promise((r) => setTimeout(r, 500));
  }
}
