/**
 * Where file contents live. Everything else (who changed what, reviews,
 * comments) is metadata in SQLite and only ever refers to content by its hash.
 *
 * Content addressing (sha-256 of the bytes) gives de-duplication for free and
 * makes every version immutable, which is what an audit trail needs.
 */
export interface StorageAdapter {
  /** Human-readable name shown in the UI footer / logs. */
  readonly name: string;
  /** Store bytes; returns their content hash. Idempotent. */
  put(data: Buffer): Promise<string>;
  /** Read the full content for a hash. */
  get(hash: string): Promise<Buffer>;
  has(hash: string): Promise<boolean>;
  /** Byte length without reading the content (used for listings). */
  size(hash: string): Promise<number>;
}
