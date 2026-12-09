/**
 * What changed between two file contents, in counts and one line, so lists
 * need not parse files. Derived data: safe to delete, computed again on demand.
 */
import type { Connection } from '../connection';

export interface DiffSummaryRow {
  a_blob: string;
  b_blob: string;
  /** the version of the diff engine's counting; summaries from another are ignored */
  engine: string;
  /** JSON diff counts */
  counts: string;
  summary: string;
}

export class DiffSummaries {
  constructor(private readonly sql: Connection) {}

  get(
    aBlob: string,
    bBlob: string,
    engine: string,
  ): Pick<DiffSummaryRow, 'counts' | 'summary'> | undefined {
    return this.sql.get(
      'SELECT counts, summary FROM diff_summaries WHERE a_blob = ? AND b_blob = ? AND engine = ?',
      aBlob,
      bBlob,
      engine,
    );
  }

  /** The first summary stored for a pair stays; the diff of the same bytes does not change. */
  put(row: DiffSummaryRow): void {
    this.sql.run(
      'INSERT OR IGNORE INTO diff_summaries (a_blob, b_blob, engine, counts, summary) VALUES (?,?,?,?,?)',
      row.a_blob,
      row.b_blob,
      row.engine,
      row.counts,
      row.summary,
    );
  }
}
