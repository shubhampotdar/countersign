/**
 * Refusing requests other sites make with a person's cookie (D6). A request
 * that changes something and is not sent with an API token must come from
 * this app's own pages: the browser says so in `Sec-Fetch-Site`, or, in
 * browsers too old to send that, in `Origin`. A request with neither header
 * is not from a browser (a script, curl), which no other site can make on a
 * person's behalf, so it is let through, as Go's CrossOriginProtection does.
 * Requests with an API token are exempt: a browser never adds one by itself.
 */
import type { NextFunction, Request, Response } from 'express';
import { HttpError } from '../errors';

const SAFE_METHODS = new Set(['GET', 'HEAD', 'OPTIONS']);

/** `origin(req)`: this app's own origin, as the browser would write it. */
export function sameOriginWrites(origin: (req: Request) => string) {
  return (req: Request, _res: Response, next: NextFunction): void => {
    if (SAFE_METHODS.has(req.method) || /^Bearer /i.test(req.header('authorization') ?? ''))
      return next();
    const site = req.header('sec-fetch-site');
    const from = req.header('origin');
    const allowed =
      site !== undefined
        ? site === 'same-origin' || site === 'none'
        : from === undefined || from === origin(req);
    if (!allowed)
      throw new HttpError(
        'forbidden',
        'This request came from another site, so it was refused. Use the app itself, or an API token.',
      );
    next();
  };
}
