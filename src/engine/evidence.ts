/**
 * Signed evidence packs. An instance signs each pack with its Ed25519 private
 * key over the pack's canonical JSON (RFC 8785) without the signature itself,
 * so anyone holding the instance's public key can check, offline, that not a
 * byte of meaning has changed since. The signature names the key by its
 * fingerprint, which the instance also shows, so a reader can tell which
 * instance signed a pack. These functions are pure; the server owns the keys.
 */
import {
  createHash,
  createPrivateKey,
  createPublicKey,
  sign,
  verify,
  type KeyObject,
} from 'node:crypto';
import { canonicalJson } from './common/canonical-json';

export { canonicalJson } from './common/canonical-json';

const ALGORITHM = 'Ed25519';
const CANONICALIZATION = 'RFC 8785, without the signature field';

export interface EvidenceSignature {
  algorithm: typeof ALGORITHM;
  /** how the signed bytes are made from the pack */
  canonicalization: typeof CANONICALIZATION;
  /** the fingerprint of the signing key (see `publicKeyId`) */
  keyId: string;
  /** the signing key's public half (PEM), so a reader can see which key signed without asking for it */
  publicKey: string;
  /** the signature, base64 */
  value: string;
}

export type SignedEvidence<T extends object> = T & { signature: EvidenceSignature };

/** What checking a pack's signature found. */
export type EvidenceVerdict =
  | { ok: true; keyId: string }
  | {
      ok: false;
      problem: 'unsigned' | 'malformed' | 'other-key' | 'altered';
      /** what was found, for a person */
      message: string;
    };

function ed25519(key: KeyObject, which: string): KeyObject {
  if (key.asymmetricKeyType !== 'ed25519')
    throw new TypeError(`The ${which} is not an Ed25519 key.`);
  return key;
}

/** The fingerprint of a public key: "sha256:" and the hex SHA-256 of its DER encoding. */
export function publicKeyId(publicKeyPem: string): string {
  const der = ed25519(createPublicKey(publicKeyPem), 'public key').export({
    type: 'spki',
    format: 'der',
  });
  return `sha256:${createHash('sha256').update(der).digest('hex')}`;
}

/** The pack without its signature field: what the signature covers. */
function unsigned(pack: object): Record<string, unknown> {
  const { signature: _signature, ...content } = pack as Record<string, unknown>;
  return content;
}

/** The bytes a signature covers. */
function signedBytes(pack: object): Buffer {
  return Buffer.from(canonicalJson(unsigned(pack)), 'utf8');
}

/** Sign a pack (replacing any signature it has); throws a TypeError if it is not JSON data. */
export function signEvidence<T extends object>(pack: T, privateKeyPem: string): SignedEvidence<T> {
  const privateKey = ed25519(createPrivateKey(privateKeyPem), 'private key');
  const publicKey = createPublicKey(privateKey).export({ type: 'spki', format: 'pem' }).toString();
  const signature: EvidenceSignature = {
    algorithm: ALGORITHM,
    canonicalization: CANONICALIZATION,
    keyId: publicKeyId(publicKey),
    publicKey,
    value: sign(null, signedBytes(pack), privateKey).toString('base64'),
  };
  return { ...pack, signature };
}

function isSignature(value: unknown): value is EvidenceSignature {
  if (typeof value !== 'object' || value === null) return false;
  const fields = value as Record<string, unknown>;
  return (
    fields.algorithm === ALGORITHM &&
    fields.canonicalization === CANONICALIZATION &&
    typeof fields.keyId === 'string' &&
    typeof fields.publicKey === 'string' &&
    typeof fields.value === 'string'
  );
}

/** Check a pack, as read from its file, against the public key of the instance that should have signed it. */
export function verifyEvidence(signedPack: unknown, publicKeyPem: string): EvidenceVerdict {
  const keyId = publicKeyId(publicKeyPem);
  if (typeof signedPack !== 'object' || signedPack === null || Array.isArray(signedPack))
    return { ok: false, problem: 'malformed', message: 'This is not an evidence pack.' };
  const signature = (signedPack as Record<string, unknown>).signature;
  if (signature === undefined)
    return { ok: false, problem: 'unsigned', message: 'The evidence pack is not signed.' };
  if (!isSignature(signature))
    return {
      ok: false,
      problem: 'malformed',
      message: 'The evidence pack’s signature is not in a form this version understands.',
    };
  if (signature.keyId !== keyId)
    return {
      ok: false,
      problem: 'other-key',
      message: `The evidence pack was signed with key ${signature.keyId}, not with key ${keyId}.`,
    };
  let content: Buffer;
  try {
    content = signedBytes(signedPack);
  } catch {
    return {
      ok: false,
      problem: 'malformed',
      message: 'The evidence pack holds values JSON cannot.',
    };
  }
  const valid = verify(
    null,
    content,
    createPublicKey(publicKeyPem),
    Buffer.from(signature.value, 'base64'),
  );
  return valid
    ? { ok: true, keyId }
    : {
        ok: false,
        problem: 'altered',
        message: 'The evidence pack was changed after it was signed.',
      };
}
