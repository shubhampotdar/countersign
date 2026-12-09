/** Versions: the stored states of a file, on Main or in a draft, like commits. */
import type { Connection } from '../connection';
import { timestamp } from '../time';
import type { Flag } from './workspaces';

/** How a version's bytes were produced. */
export type VersionSource = 'initial' | 'upload' | 'editor' | 'merge';

/** How the file was written: uploaded as is, copied, patched in place, or rebuilt. */
export type WriteMode = 'upload' | 'copy' | 'patch' | 'rebuild';

export interface VersionRow {
  id: number;
  file_id: number;
  /** null for versions of Main */
  draft_id: number | null;
  number: number;
  /** SHA-256 of the bytes, the key in the blob store */
  blob: string;
  size: number;
  parent_id: number | null;
  merge_parent_id: number | null;
  message: string;
  author_id: string;
  created_at: string;
  change_request_id: number | null;
  source: VersionSource;
  original_name: string | null;
  tag: string | null;
  locked: Flag;
  locked_by: string | null;
  locked_at: string | null;
  write_mode: WriteMode | null;
  /** JSON string[] */
  notices: string | null;
}

export type NewVersion = Pick<
  VersionRow,
  'file_id' | 'draft_id' | 'number' | 'blob' | 'size' | 'message' | 'author_id' | 'source'
> &
  Partial<
    Pick<
      VersionRow,
      | 'parent_id'
      | 'merge_parent_id'
      | 'change_request_id'
      | 'original_name'
      | 'write_mode'
      | 'notices'
    >
  >;

/** A change request merged into Main, with the Main version its merge produced. */
export interface MergedIntoMain {
  id: number;
  number: number;
  title: string;
  author_id: string;
  version_number: number;
  merged_at: string;
  merged_by: string;
}

export class Versions {
  constructor(private readonly sql: Connection) {}

  get(id: number): VersionRow | undefined {
    return this.sql.get<VersionRow>('SELECT * FROM versions WHERE id = ?', id);
  }

  /** Main's versions, newest first. */
  mainOf(fileId: number): VersionRow[] {
    return this.sql.all<VersionRow>(
      'SELECT * FROM versions WHERE file_id = ? AND draft_id IS NULL ORDER BY number DESC',
      fileId,
    );
  }

  ofDraft(draftId: number, order: 'oldest first' | 'newest first'): VersionRow[] {
    const direction = order === 'oldest first' ? 'ASC' : 'DESC';
    return this.sql.all<VersionRow>(
      `SELECT * FROM versions WHERE draft_id = ? ORDER BY number ${direction}`,
      draftId,
    );
  }

  /** Every version of a file: Main's first, then the drafts', each newest first. */
  allOf(fileId: number): VersionRow[] {
    return this.sql.all<VersionRow>(
      'SELECT * FROM versions WHERE file_id = ? ORDER BY draft_id IS NOT NULL, number DESC',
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
         created_at, change_request_id, source, original_name, write_mode, notices)
       VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)`,
      v.file_id,
      v.draft_id,
      v.number,
      v.blob,
      v.size,
      v.parent_id ?? null,
      v.merge_parent_id ?? null,
      v.message,
      v.author_id,
      timestamp(),
      v.change_request_id ?? null,
      v.source,
      v.original_name ?? null,
      v.write_mode ?? null,
      v.notices ?? null,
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
