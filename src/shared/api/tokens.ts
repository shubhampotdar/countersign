/**
 * Personal API tokens, for scripts and other tools. A token is sent as
 * `Authorization: Bearer csk_<id>_<secret>`. It acts as the person who made
 * it, never with more access than they have, and only for reading (`read`:
 * GET requests) or for everything they may do (`write`). The secret is shown
 * once, when the token is made; the server keeps only its hash.
 */
import { z } from 'zod';
import { Id, IdParam, Ok, PageQuery, Timestamp, page } from './common';
import { endpoint } from './endpoint';

export const TokenScope = z.enum(['read', 'write']);
export type TokenScope = z.infer<typeof TokenScope>;

export const ApiToken = z.object({
  id: Id,
  name: z.string(),
  scope: TokenScope,
  createdAt: Timestamp,
  /** null: it does not expire */
  expiresAt: Timestamp.nullable(),
  /** null: never used */
  lastUsedAt: Timestamp.nullable(),
});
export type ApiToken = z.infer<typeof ApiToken>;

export const ApiTokenPage = page(ApiToken);

export const CreateTokenBody = z.strictObject({
  /** what it is for, so it can be recognised in the list */
  name: z.string().trim().min(1, 'must not be empty').max(100),
  scope: TokenScope,
  /** must be in the future; null for a token that does not expire */
  expiresAt: Timestamp.nullable(),
});
export type CreateTokenBody = z.infer<typeof CreateTokenBody>;

export const TokenCreated = z.object({
  token: ApiToken,
  /** the whole token, `csk_<id>_<secret>`: shown this once */
  secret: z.string(),
});
export type TokenCreated = z.infer<typeof TokenCreated>;

/** Newest first. Tokens that expired are listed until they are revoked. */
export const listTokens = endpoint({
  method: 'GET',
  path: '/me/tokens',
  summary: 'Your API tokens',
  access: 'session',
  query: PageQuery,
  response: ApiTokenPage,
});

export const createToken = endpoint({
  method: 'POST',
  path: '/me/tokens',
  summary: 'Make an API token',
  access: 'session',
  body: CreateTokenBody,
  response: TokenCreated,
});

export const revokeToken = endpoint({
  method: 'DELETE',
  path: '/me/tokens/:id',
  summary: 'Revoke one of your API tokens',
  access: 'session',
  params: z.object({ id: IdParam }),
  response: Ok,
});
