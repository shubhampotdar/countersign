/**
 * Who is making a request, and whether they may call the route at all. A
 * request carries an API token (`Authorization: Bearer`), or a session cookie,
 * or nothing; in the demo, nothing means the demo's visitor (D9). Each
 * endpoint declares its access: `public`, `user` (a person, by session or by
 * a token whose scope covers the method) or `session` (a person in the
 * browser; tokens are refused). What a person may do once admitted is A3's
 * policy; this only decides whether anyone is there.
 */
import type { Request, Response } from 'express';
import type { EndpointSpec } from '../../shared/api/endpoint';
import type { TokenScope } from '../../shared/api/tokens';
import type { UserRow } from '../db/tables/users';
import { HttpError } from '../errors';
import { authenticateToken } from './api-tokens';
import { clearedSessionCookie, readCookie, sessionCookie, sessionCookieName } from './cookies';
import type { Client, IdentityCore } from './core';
import { describeDevice } from './device';
import { resumeSession, startSession } from './sessions';

export type Auth =
  | { via: 'session'; user: UserRow; sessionId: number }
  | { via: 'token'; user: UserRow; tokenId: number; scope: TokenScope }
  /** the demo's visitor, before they choose a person: nobody signed in, so no session */
  | { via: 'demo'; user: UserRow };

export interface GateOptions {
  core: IdentityCore;
  /** COUNTERSIGN_BASE_URL; undefined takes the origin of each request */
  baseUrl: string | undefined;
  /** in the demo only: who a request without a session acts as */
  visitor?: () => UserRow | undefined;
}

const BEARER = /^Bearer\s+(\S+)$/i;

export class Gate {
  constructor(private readonly options: GateOptions) {}

  /** The app is served over HTTPS, so its cookie must be Secure. */
  secure(req: Request): boolean {
    const { baseUrl } = this.options;
    return baseUrl ? baseUrl.startsWith('https:') : req.secure;
  }

  /** Where the app is opened, for links and the same-origin check. */
  origin(req: Request): string {
    return this.options.baseUrl ?? `${req.protocol}://${req.get('host') ?? 'localhost'}`;
  }

  client(req: Request): Client {
    return { address: req.ip ?? '', device: describeDevice(req.get('user-agent')) };
  }

  /** Who is making the request, or null. A token that does not work is a 401, not "nobody". */
  authenticate(req: Request, res: Response): Auth | null {
    const { core, visitor } = this.options;
    const bearer = BEARER.exec(req.header('authorization') ?? '');
    if (bearer) {
      const { token, user } = authenticateToken(core, bearer[1]);
      return { via: 'token', user, tokenId: token.id, scope: token.scope };
    }
    const secure = this.secure(req);
    const cookie = readCookie(req.header('cookie'), sessionCookieName(secure));
    if (cookie) {
      const active = resumeSession(core, cookie, this.client(req));
      if (active) return { via: 'session', user: active.user, sessionId: active.session.id };
      // ended or expired: tell the browser to drop it
      res.append('Set-Cookie', clearedSessionCookie(secure));
    }
    const user = visitor?.();
    return user ? { via: 'demo', user } : null;
  }

  /**
   * Start a session for `userId` and give this browser its cookie. The session
   * the request came with, if any, ends: a sign-in always gets a new token.
   */
  signIn(req: Request, res: Response, userId: string, current: Auth | null): void {
    const { core } = this.options;
    if (current?.via === 'session') core.db.sessions.delete(current.sessionId, current.user.id);
    const { token } = startSession(core, userId, this.client(req));
    const secure = this.secure(req);
    res.append('Set-Cookie', sessionCookie(token, secure, core.settings.sessionMaxMs));
  }

  /** End the session this request came with, if any, and drop the cookie. */
  signOut(req: Request, res: Response, auth: Auth | null): void {
    if (auth?.via === 'session') this.options.core.db.sessions.delete(auth.sessionId, auth.user.id);
    res.append('Set-Cookie', clearedSessionCookie(this.secure(req)));
  }
}

/** Refuse a request the endpoint's access does not admit. */
export function admit(endpoint: EndpointSpec, auth: Auth | null): void {
  if (endpoint.access === 'public') return;
  if (!auth) throw new HttpError('unauthenticated', 'Sign in to continue.');
  if (auth.via !== 'token') return;
  if (endpoint.access === 'session')
    throw new HttpError(
      'forbidden',
      'An API token cannot do this. Sign in to the app in a browser to do it.',
    );
  if (auth.scope === 'read' && endpoint.method !== 'GET')
    throw new HttpError(
      'forbidden',
      'This API token can only read. Make a token with the write scope to change things.',
    );
}
