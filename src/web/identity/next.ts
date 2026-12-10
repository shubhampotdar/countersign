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

/** The sign-in page, asked to come back to `path` afterwards. */
export function signInFor(path: string): string {
  return path === '/' ? '/sign-in' : `/sign-in?next=${encodeURIComponent(path)}`;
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
