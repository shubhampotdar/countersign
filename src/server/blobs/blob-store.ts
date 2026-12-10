/**
 * Where file contents live. Everything else (who changed what, reviews,
 * comments) is metadata in the database and refers to contents only by the
 * SHA-256 of their bytes. Content addressing makes every stored version
 * immutable, which an audit trail needs, and stores identical files once.
 *
 * An upload is streamed into the staging folder and hashed as it arrives
 * (D3), checked there, and only then adopted into the store under its hash.
 */
import type { Readable } from 'node:stream';

/** A file in the staging folder, named by the hash it will be stored under. */
export interface StagedFile {
  path: string;
  sha256: string;
  size: number;
}

/** A stored file and when it was last stored, for collection. */
export interface StoredBlob {
  hash: string;
  storedAt: number;
}

export interface BlobStore {
  /** Store bytes; returns their SHA-256 in hex. Storing the same bytes again changes nothing. */
  put(data: Buffer): Promise<string>;
  /** The bytes stored under a hash. Fails when there are none. */
  get(hash: string): Promise<Buffer>;
  has(hash: string): Promise<boolean>;
  /** The size of a stored file in bytes. */
  size(hash: string): Promise<number>;
  /** Write a stream to the staging folder, hashing it as it arrives. */
  stage(data: Readable): Promise<StagedFile>;
  /** Move a staged file into the store under its hash; returns the hash. */
  adopt(file: StagedFile): Promise<string>;
  /** Every stored file. */
  list(): AsyncIterable<StoredBlob>;
  /** Staged files, by path, with when they were written. */
  staged(): AsyncIterable<{ path: string; writtenAt: number }>;
  /**
   * Delete a stored file unless it was stored (or stored again) at or after
   * `olderThan` (ms since the epoch); true when it was deleted. A store of the
   * same bytes at the same moment keeps them.
   */
  /**
   * Delete a stored file last stored before `olderThan`, unless `inUse` says
   * otherwise once the file is moved aside (a use may arrive meanwhile).
   */
  collect(hash: string, olderThan: number, inUse?: () => boolean): Promise<boolean>;
  deleteStaged(path: string): Promise<void>;
  /**
   * Tidy up after a process that stopped part way: put back each file a
   * collection moved aside (the next collection judges it again), and delete
   * half-written ones. Only before anything else uses the store.
   */
  recover(): Promise<{ restored: number; removed: number }>;
}

/** A SHA-256 in lower-case hex, as blobs are named. */
export const BLOB_HASH = /^[a-f0-9]{64}$/;
