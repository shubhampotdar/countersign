/**
 * Where to go after signing in: the page that asked for it, if it is a page of this app. The
 * address is resolved as the browser would resolve it, so whatever it drops or reads differently
 * (tabs and line breaks, backslashes, "//host") cannot lead to another site.
 */
export function nextPath(search: string, origin = window.location.origin): string {
  const next = new URLSearchParams(search).get('next');
  if (!next?.startsWith('/')) return '/';
  let url: URL;
  try {
    url = new URL(next, origin);
  } catch {
    return '/';
  }
  // "/.//host" resolves to the path "//host", which a link would read as another site
  if (url.origin !== origin || url.pathname.startsWith('//')) return '/';
  return url.pathname + url.search + url.hash;
}

/**
 * The sign-in page, asked to come back to `path` afterwards; `person`: whose page it was, when
 * known (their session ended), so someone else signing in starts on their own home page instead.
 */
export function signInFor(path: string, person?: string): string {
  if (path === '/') return '/sign-in';
  const as = person ? `&as=${encodeURIComponent(person)}` : '';
  return `/sign-in?next=${encodeURIComponent(path)}${as}`;
}

/** Said on the home page when the page left open was someone else's. */
export const NOT_YOUR_PAGE =
  'The page open before you signed in was another person’s, so you start on your home page.';

/**
 * Where `me` goes after signing in: the page asked for, unless it was left open by someone else,
 * whose page `me` may not be able to see; then home, with `notice` saying why.
 */
export function nextFor(search: string, me: string): { path: string; notice: string | null } {
  const as = new URLSearchParams(search).get('as');
  if (as !== null && as !== me) return { path: '/', notice: NOT_YOUR_PAGE };
  return { path: nextPath(search), notice: null };
}

/** The token a link carries after "#": kept out of the address the server sees and logs. */
export function tokenFrom(hash: string): string {
  const raw = hash.replace(/^#/, '');
  try {
    return decodeURIComponent(raw);
  } catch {
    // a link cut short in an email; the server will say the token is unknown
    return raw;
  }
}
