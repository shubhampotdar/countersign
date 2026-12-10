/**
 * Uploads streamed to the staging folder and hashed as they arrive (D3): the
 * request never holds a whole file in memory. Multer reads the multipart body
 * and hands each file's stream here; a staged file is checked by an engine
 * task and adopted into the blob store, and whatever the request leaves in the
 * staging folder is deleted when it ends.
 */
import type { Request } from 'express';
import type { StorageEngine } from 'multer';
import type { BlobStore, StagedFile } from '../blobs/blob-store';

/** A file from a multipart upload, in the staging folder. */
export interface UploadedFile extends StagedFile {
  /** the name it had on the sender's computer */
  name: string;
}

/** What this storage adds to the file multer describes. */
interface Staged {
  path: string;
  size: number;
  sha256: string;
}

export function stagingStorage(blobs: BlobStore): StorageEngine {
  return {
    _handleFile(_req, file, done) {
      blobs.stage(file.stream).then(
        (staged) => done(null, staged satisfies Staged as Partial<Express.Multer.File>),
        (e: unknown) => done(e),
      );
    },
    _removeFile(_req, file, done) {
      blobs.deleteStaged(file.path).then(
        () => done(null),
        (e: unknown) => done(e as Error),
      );
    },
  };
}

/** The staged files of a request, by field name. */
export function uploadsOf(req: Request): Record<string, UploadedFile> {
  const files: Record<string, UploadedFile> = {};
  if (!req.files || Array.isArray(req.files)) return files;
  for (const [field, [file]] of Object.entries(req.files)) {
    if (!file) continue;
    const { sha256 } = file as Express.Multer.File & Staged;
    files[field] = { name: file.originalname, path: file.path, size: file.size, sha256 };
  }
  return files;
}

/** Delete what a request left in the staging folder: anything not adopted into the store. */
export async function discardUploads(blobs: BlobStore, req: Request): Promise<void> {
  await Promise.all(Object.values(uploadsOf(req)).map((file) => blobs.deleteStaged(file.path)));
}
