/**
 * Secrets handed to people (session cookies, API tokens, invitation and reset
 * links) are 256 random bits. The database keeps only their SHA-256, so a copy
 * of the database cannot be used to sign in. SHA-256 without a salt is enough
 * here, unlike for passwords: the secrets are random, so there is nothing to
 * guess.
 */
import { createHash, randomBytes, timingSafeEqual } from 'node:crypto';

const SECRET_BYTES = 32;

/** A new secret, as base64url text (43 characters). */
export function newSecret(): string {
  return randomBytes(SECRET_BYTES).toString('base64url');
}

/** What is stored in place of a secret. */
export function hashSecret(secret: string): string {
  return createHash('sha256').update(secret, 'utf8').digest('hex');
}

/** Compare two stored hashes in constant time. */
export function sameHash(a: string, b: string): boolean {
  const x = Buffer.from(a, 'hex');
  const y = Buffer.from(b, 'hex');
  return x.length === y.length && timingSafeEqual(x, y);
}

/** A new id for a person: 12 characters, safe in a URL. */
export function newUserId(): string {
  return randomBytes(9).toString('base64url');
}
