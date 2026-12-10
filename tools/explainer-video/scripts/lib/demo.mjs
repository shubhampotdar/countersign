/**
 * Acting as one of the demo's sample people. The demo has no passwords: POST /api/demo/sign-in with a
 * person's id starts a session as them, carried by the session cookie. Calls from this tool send that
 * cookie; pages in Chrome sign in from the page itself, so the browser keeps the cookie.
 */
import { BASE } from './config.mjs';

const COOKIE = 'countersign_session';
const sessions = new Map();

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

/** In a page of the app: become `user`, as the demo's person menu does. */
export async function actInPage(page, user) {
  const status = await page.evaluate(async (u) => {
    const r = await fetch('/api/demo/sign-in', {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ userId: u }),
    });
    return r.status;
  }, user);
  if (status !== 200) throw new Error(`signing in as ${user} in the page: ${status}`);
}
