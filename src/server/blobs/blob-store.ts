/**
 * Where file contents live. Everything else (who changed what, reviews,
 * comments) is metadata in the database and refers to contents only by the
 * SHA-256 of their bytes. Content addressing makes every stored version
 * immutable, which an audit trail needs, and stores identical files once.
 */
export interface BlobStore {
  /** Store bytes; returns their SHA-256 in hex. Storing the same bytes again changes nothing. */
  put(data: Buffer): Promise<string>;
  /** The bytes stored under a hash. Fails when there are none. */
  get(hash: string): Promise<Buffer>;
  has(hash: string): Promise<boolean>;
}

/** A SHA-256 in lower-case hex, as blobs are named. */
export const BLOB_HASH = /^[a-f0-9]{64}$/;
