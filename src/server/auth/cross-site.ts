/**
 * Refusing requests other sites make with a person's cookie (D6). A request
 * that changes something and is not sent with an API token must come from
 * this app's own pages: the browser says so in `Sec-Fetch-Site`, or, in
 * browsers too old to send that, in `Origin`. A request with neither header
 * is not from a browser (a script, curl), which no other site can make on a
 * person's behalf, so it is let through, as Go's CrossOriginProtection does.
 * A request an API token authenticated is exempt: a browser never adds one by
 * itself. The exemption follows how the request was authenticated, not what
 * its headers look like, so the check runs after authentication (api/route.ts).
 */
import type { Request } from 'express';
import { HttpError } from '../errors';

const SAFE_METHODS = new Set(['GET', 'HEAD', 'OPTIONS']);

/** Refuse a write another site made; `origin` is this app's own, as a browser writes it. */
export function checkSameOrigin(req: Request, origin: string): void {
  if (SAFE_METHODS.has(req.method)) return;
  const site = req.header('sec-fetch-site');
  const from = req.header('origin');
  const allowed =
    site !== undefined
      ? site === 'same-origin' || site === 'none'
      : from === undefined || from === origin;
  if (!allowed)
    throw new HttpError(
      'forbidden',
      'This request came from another site, so it was refused. Use the app itself, or an API token.',
    );
}
