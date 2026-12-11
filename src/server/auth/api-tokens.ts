/**
 * Personal API tokens (D7): `csk_<id>_<secret>`, sent as
 * `Authorization: Bearer <token>`. The id finds the row; the secret is checked
 * against its stored hash in constant time. A token acts as its owner, never
 * with more access, and a `read` token only reads.
 */
import type { ApiToken, CreateTokenBody, TokenCreated } from '../../shared/api/tokens';
import type { ApiTokenRow } from '../db/tables/api-tokens';
import type { UserRow } from '../db/tables/users';
import { HttpError } from '../errors';
import { type IdentityCore, notInDemo } from './core';
import { hashSecret, newSecret, sameHash } from './secrets';

const TOKEN = /^csk_(\d{1,15})_([\w-]{43})$/;
const TOUCH_EVERY_MS = 60_000;

function invalid(): HttpError {
  return new HttpError(
    'unauthenticated',
    'This API token is not valid: it was revoked, it has expired, or it was copied wrongly.',
  );
}

function view(row: ApiTokenRow): ApiToken {
  const { id, name, scope, createdAt, expiresAt, lastUsedAt } = row;
  return { id, name, scope, createdAt, expiresAt, lastUsedAt };
}

export function listTokens(core: IdentityCore, userId: string): ApiToken[] {
  return core.db.apiTokens.ofUser(userId).map(view);
}

export function createToken(
  core: IdentityCore,
  userId: string,
  body: CreateTokenBody,
): TokenCreated {
  notInDemo(core, 'API tokens');
  if (body.expiresAt !== null && Date.parse(body.expiresAt) <= core.now())
    throw new HttpError('invalid_request', 'expiresAt must be in the future.', {
      fields: [{ path: 'expiresAt', message: 'must be in the future' }],
    });
  const secret = newSecret();
  const id = core.db.apiTokens.insert({
    userId,
    name: body.name,
    scope: body.scope,
    expiresAt: body.expiresAt,
    secretHash: hashSecret(secret),
  });
  const row = core.db.apiTokens.get(id);
  if (!row) throw new Error(`API token ${id} was not stored`);
  return { token: view(row), secret: `csk_${id}_${secret}` };
}

export function revokeToken(core: IdentityCore, userId: string, id: number): void {
  if (!core.db.apiTokens.delete(id, userId))
    throw new HttpError('not_found', 'You have no API token with this id.');
}

/**
 * The token in an Authorization header and its owner; 401 for any token that
 * does not work. Reading it writes nothing: `tokenUsed` marks it used, once
 * the request is let through.
 */
export function authenticateToken(
  core: IdentityCore,
  presented: string,
): { token: ApiTokenRow; user: UserRow } {
  const match = TOKEN.exec(presented);
  if (!match) throw invalid();
  const token = core.db.apiTokens.get(Number(match[1]));
  if (!token || !sameHash(token.secretHash, hashSecret(match[2]))) throw invalid();
  const now = core.now();
  if (token.expiresAt !== null && Date.parse(token.expiresAt) <= now) throw invalid();
  const user = core.db.users.get(token.userId);
  if (!user) throw invalid();
  return { token, user };
}

/** Mark a token used: the first time, or not for a while. */
export function tokenUsed(core: IdentityCore, token: ApiTokenRow): void {
  if (token.lastUsedAt === null || core.now() - Date.parse(token.lastUsedAt) >= TOUCH_EVERY_MS)
    core.db.apiTokens.touch(token.id);
}
