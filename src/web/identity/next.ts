/** Where to go after signing in: the page that asked for it, if it is a page of this app. */
export function nextPath(search: string): string {
  const next = new URLSearchParams(search).get('next');
  // only a path on this site: "//host" and "/\host" would leave it
  return next && next.startsWith('/') && !next.startsWith('//') && !next.startsWith('/\\')
    ? next
    : '/';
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
