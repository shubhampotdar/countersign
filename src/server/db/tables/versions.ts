/** Versions: the stored states of a file, on Main or in a draft, like commits. */
import type { Connection } from '../connection';
import { FlagReader } from '../flags';
import { timestamp } from '../time';

/** How a version's bytes were produced. */
export type VersionSource = 'initial' | 'upload' | 'editor' | 'merge';

/** How the file was written: uploaded as is, copied, patched in place, or rebuilt. */
export type WriteMode = 'upload' | 'copy' | 'patch' | 'rebuild';

export interface VersionRow {
  id: number;
  fileId: number;
  /** null for versions of Main */
  draftId: number | null;
  number: number;
  /** SHA-256 of the bytes, the key in the blob store */
  blob: string;
  size: number;
  parentId: number | null;
  mergeParentId: number | null;
  message: string;
  authorId: string;
  createdAt: string;
  changeRequestId: number | null;
  source: VersionSource;
  originalName: string | null;
  tag: string | null;
  locked: boolean;
  lockedBy: string | null;
  lockedAt: string | null;
  writeMode: WriteMode | null;
  /** JSON string[] */
  notices: string | null;
  /** JSON string[]: cells the writer could not recalculate, which the file read back does not know */
  notRecalculated: string | null;
}

export type NewVersion = Pick<
  VersionRow,
  'fileId' | 'draftId' | 'number' | 'blob' | 'size' | 'message' | 'authorId' | 'source'
> &
  Partial<
    Pick<
      VersionRow,
      | 'parentId'
      | 'mergeParentId'
      | 'changeRequestId'
      | 'originalName'
      | 'writeMode'
      | 'notices'
      | 'notRecalculated'
    >
  >;

/** A change request merged into Main, with the Main version its merge produced. */
export interface MergedIntoMain {
  id: number;
  number: number;
  title: string;
  authorId: string;
  versionNumber: number;
  mergedAt: string;
  mergedBy: string;
}

export class Versions {
  private readonly rows: FlagReader<VersionRow, 'locked'>;

  constructor(private readonly sql: Connection) {
    this.rows = new FlagReader(sql, ['locked']);
  }

  /** Whether any version, of any file, is these bytes. */
  usesBlob(blob: string): boolean {
    return (
      this.sql.get('SELECT 1 AS used FROM versions WHERE blob = ? LIMIT 1', blob) !== undefined
    );
  }

  get(id: number): VersionRow | undefined {
    return this.rows.get('SELECT * FROM versions WHERE id = ?', id);
  }

  /** Main's versions, newest first. */
  /** A page of Main's versions, newest first: `limit` of them numbered below `below`. */
  mainPage(fileId: number, below: number, limit: number): VersionRow[] {
    return this.rows.all(
      'SELECT * FROM versions WHERE file_id = ? AND draft_id IS NULL AND number < ? ORDER BY number DESC LIMIT ?',
      fileId,
      below,
      limit,
    );
  }

  /** A page of a draft's versions, newest first: `limit` below number `below`. */
  draftPage(draftId: number, below: number, limit: number): VersionRow[] {
    return this.rows.all(
      'SELECT * FROM versions WHERE draft_id = ? AND number < ? ORDER BY number DESC LIMIT ?',
      draftId,
      below,
      limit,
    );
  }

  mainOf(fileId: number): VersionRow[] {
    return this.rows.all(
      'SELECT * FROM versions WHERE file_id = ? AND draft_id IS NULL ORDER BY number DESC',
      fileId,
    );
  }

  ofDraft(draftId: number, order: 'oldest first' | 'newest first'): VersionRow[] {
    const direction = order === 'oldest first' ? 'ASC' : 'DESC';
    return this.rows.all(
      `SELECT * FROM versions WHERE draft_id = ? ORDER BY number ${direction}`,
      draftId,
    );
  }

  /** Every version of a file: Main's first, then the drafts', each newest first. */
  allOf(fileId: number): VersionRow[] {
    return this.rows.all(
      'SELECT * FROM versions WHERE file_id = ? ORDER BY draft_id IS NOT NULL, number DESC',
      fileId,
    );
  }

  countOnMain(fileId: number): number {
    return this.sql.scalar(
      'SELECT COUNT(*) AS n FROM versions WHERE file_id = ? AND draft_id IS NULL',
      fileId,
    );
  }

  countInDraft(draftId: number): number {
    return this.sql.scalar('SELECT COUNT(*) AS n FROM versions WHERE draft_id = ?', draftId);
  }

  nextDraftNumber(draftId: number): number {
    return (
      this.sql.scalar(
        'SELECT COALESCE(MAX(number),0) AS n FROM versions WHERE draft_id = ?',
        draftId,
      ) + 1
    );
  }

  nextMainNumber(fileId: number): number {
    return (
      this.sql.scalar(
        'SELECT COALESCE(MAX(number),0) AS n FROM versions WHERE file_id = ? AND draft_id IS NULL',
        fileId,
      ) + 1
    );
  }

  /** How many Main versions came after version `number`. */
  countMainAfter(fileId: number, number: number): number {
    return this.sql.scalar(
      'SELECT COUNT(*) AS n FROM versions WHERE file_id = ? AND draft_id IS NULL AND number > ?',
      fileId,
      number,
    );
  }

  /** A locked version of the file already has this name (case ignored). */
  lockedNameTaken(fileId: number, tag: string): boolean {
    return !!this.sql.get(
      'SELECT id FROM versions WHERE file_id = ? AND locked = 1 AND lower(tag) = lower(?)',
      fileId,
      tag,
    );
  }

  insert(v: NewVersion): number {
    return this.sql.run(
      `INSERT INTO versions (file_id, draft_id, number, blob, size, parent_id, merge_parent_id, message, author_id,
         created_at, change_request_id, source, original_name, write_mode, notices, not_recalculated)
       VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)`,
      v.fileId,
      v.draftId,
      v.number,
      v.blob,
      v.size,
      v.parentId ?? null,
      v.mergeParentId ?? null,
      v.message,
      v.authorId,
      timestamp(),
      v.changeRequestId ?? null,
      v.source,
      v.originalName ?? null,
      v.writeMode ?? null,
      v.notices ?? null,
      v.notRecalculated ?? null,
    ).id;
  }

  lock(id: number, tag: string, by: string): void {
    this.sql.run(
      'UPDATE versions SET tag = ?, locked = 1, locked_by = ?, locked_at = ? WHERE id = ?',
      tag,
      by,
      timestamp(),
      id,
    );
  }

  setTag(id: number, tag: string | null): void {
    this.sql.run('UPDATE versions SET tag = ? WHERE id = ?', tag, id);
  }

  /** Change requests merged into Main after version `number`, oldest first. */
  mergedAfter(fileId: number, number: number): MergedIntoMain[] {
    return this.sql.all<MergedIntoMain>(
      `SELECT v.number AS version_number, v.created_at AS merged_at, v.author_id AS merged_by,
         c.id, c.number, c.title, c.author_id
       FROM versions v JOIN change_requests c ON c.id = v.change_request_id
       WHERE v.file_id = ? AND v.draft_id IS NULL AND v.number > ? ORDER BY v.number`,
      fileId,
      number,
    );
  }
}
