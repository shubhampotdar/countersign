/** For each sheet of a workbook, the column its rows are matched by when compared (R3). */
import type { Connection } from '../connection';

export interface RowKey {
  /** as it was given; matched in any letters */
  sheet: string;
  /** 1-based */
  column: number;
}

export class RowKeys {
  constructor(private readonly sql: Connection) {}

  /** In the order of their sheets' names, in any letters. */
  of(fileId: number): RowKey[] {
    return this.sql.all<RowKey>(
      `SELECT sheet, column_number AS "column" FROM file_row_keys WHERE file_id = ?
       ORDER BY sheet_key`,
      fileId,
    );
  }

  /** The column kept for a sheet, in any letters; null when none. */
  for(fileId: number, sheet: string): number | null {
    return (
      this.sql.get<{ column: number }>(
        'SELECT column_number AS "column" FROM file_row_keys WHERE file_id = ? AND sheet_key = ?',
        fileId,
        sheet.toLowerCase(),
      )?.column ?? null
    );
  }

  /** Keep `column` for a sheet, or with null, keep none. */
  set(fileId: number, sheet: string, column: number | null): void {
    if (column === null)
      this.sql.run(
        'DELETE FROM file_row_keys WHERE file_id = ? AND sheet_key = ?',
        fileId,
        sheet.toLowerCase(),
      );
    else
      this.sql.run(
        `INSERT INTO file_row_keys (file_id, sheet_key, sheet, column_number) VALUES (?,?,?,?)
         ON CONFLICT (file_id, sheet_key) DO UPDATE SET sheet = excluded.sheet,
           column_number = excluded.column_number`,
        fileId,
        sheet.toLowerCase(),
        sheet,
        column,
      );
  }
}
