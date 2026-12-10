/**
 * What every response carries, and which requests are answered at all (D15):
 * security headers, a Host the instance answers to, and no caching of the
 * API by anyone.
 */
import type { NextFunction, Request, RequestHandler, Response } from 'express';
import helmet from 'helmet';
import { type Config, isLoopback } from '../config';

/** A year: browsers keep to HTTPS for this long after a visit. */
const HSTS_SECONDS = 365 * 24 * 60 * 60;

/** Host names that only this machine can reach. */
const LOOPBACK_HOSTS = new Set(['localhost', '127.0.0.1', '[::1]']);

/** The paths a load balancer or an orchestrator asks for by address, whatever the Host. */
export const PROBE_PATHS: ReadonlySet<string> = new Set(['/healthz', '/readyz']);

/**
 * Helmet with a Content-Security-Policy that allows the app's own files only:
 * no inline script, no other origin, no framing. HSTS only when the instance
 * is reached over HTTPS, since a browser that saw it would refuse plain HTTP.
 */
export function securityHeaders(config: Pick<Config, 'baseUrl'>): RequestHandler {
  const https = config.baseUrl?.startsWith('https://') ?? false;
  return helmet({
    contentSecurityPolicy: {
      useDefaults: false,
      directives: {
        defaultSrc: ["'self'"],
        scriptSrc: ["'self'"],
        styleSrc: ["'self'"],
        // the tab's icon is a data: SVG
        imgSrc: ["'self'", 'data:', 'blob:'],
        fontSrc: ["'self'"],
        connectSrc: ["'self'"],
        objectSrc: ["'none'"],
        baseUri: ["'none'"],
        formAction: ["'self'"],
        frameAncestors: ["'none'"],
      },
    },
    strictTransportSecurity: https ? { maxAge: HSTS_SECONDS, includeSubDomains: false } : false,
    xFrameOptions: { action: 'deny' },
    referrerPolicy: { policy: 'no-referrer' },
  });
}

/**
 * The Host names a request may name. With a base URL, its host alone; with
 * none and a loopback listen address, the names of this machine; otherwise
 * any, since the instance cannot know the names it is reached by. A DNS
 * rebinding page names its own host, so it is refused (D15).
 */
export function allowedHosts(config: Pick<Config, 'baseUrl' | 'host'>): ReadonlySet<string> | null {
  if (config.baseUrl) return new Set([new URL(config.baseUrl).host]);
  if (isLoopback(config.host)) return LOOPBACK_HOSTS;
  return null;
}

/** The host name of a Host header, without its port. */
function hostName(host: string): string {
  return host.startsWith('[') ? host.slice(0, host.indexOf(']') + 1) : host.split(':')[0];
}

/**
 * Refuse a request whose Host is not one the instance answers to. With a base
 * URL the port must match too; on loopback any port does, since the dev server
 * forwards from its own. The probes are exempt: they come by address.
 */
export function hostCheck(config: Pick<Config, 'baseUrl' | 'host'>): RequestHandler {
  const allowed = allowedHosts(config);
  const withPort = Boolean(config.baseUrl);
  // `https://x` and `x:443` are the same place; URL leaves a default port out of `host`
  const defaultPort = config.baseUrl
    ? new URL(config.baseUrl).protocol === 'https:'
      ? ':443'
      : ':80'
    : '';
  return (req: Request, res: Response, next: NextFunction): void => {
    if (!allowed || PROBE_PATHS.has(req.path)) {
      next();
      return;
    }
    // the Host header itself, never X-Forwarded-Host: a client can send that one through a proxy
    let host = (req.headers.host ?? '').toLowerCase();
    if (defaultPort && host.endsWith(defaultPort)) host = host.slice(0, -defaultPort.length);
    if (allowed.has(withPort ? host : hostName(host))) {
      next();
      return;
    }
    res
      .status(421)
      .type('text/plain')
      .send('This server does not answer to that host name. Check COUNTERSIGN_BASE_URL.');
  };
}

/** API answers hold private data: nothing may keep them, not the browser and not a proxy. */
export function noStore(_req: Request, res: Response, next: NextFunction): void {
  res.setHeader('Cache-Control', 'no-store');
  next();
}
