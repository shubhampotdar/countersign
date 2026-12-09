/**
 * The signed-in person's sessions: every browser where they are signed in,
 * so they can sign out of one they no longer use.
 */
import { z } from 'zod';
import { Id, IdParam, Ok, PageQuery, Timestamp, page } from './common';
import { endpoint } from './endpoint';

export const Session = z.object({
  id: Id,
  /** this browser */
  current: z.boolean(),
  createdAt: Timestamp,
  lastSeenAt: Timestamp,
  /** when it ends unless used again (idle timeout), or its absolute end, whichever is sooner */
  expiresAt: Timestamp,
  /** the browser and system, in a few words ("Firefox on macOS"); empty when unknown */
  device: z.string(),
  /** the network address it was last used from */
  address: z.string(),
});
export type Session = z.infer<typeof Session>;

export const SessionPage = page(Session);

export const listSessions = endpoint({
  method: 'GET',
  path: '/me/sessions',
  summary: 'Your sessions, most recently used first',
  access: 'session',
  query: PageQuery,
  response: SessionPage,
});

/** Ending the current session signs this browser out. */
export const endSession = endpoint({
  method: 'DELETE',
  path: '/me/sessions/:id',
  summary: 'End one of your sessions',
  access: 'session',
  params: z.object({ id: IdParam }),
  response: Ok,
});

export const endOtherSessions = endpoint({
  method: 'POST',
  path: '/me/sessions/end-others',
  summary: 'End every session but this one',
  access: 'session',
  response: z.object({ ended: z.number().int().min(0) }),
});
