/**
 * What changed between two file contents, in counts and one line, so lists
 * need not parse files. Derived data: safe to delete, computed again on demand.
 */
import type { Connection } from '../connection';

export interface DiffSummaryRow {
  aBlob: string;
  bBlob: string;
  /** the version of the diff engine's counting; summaries from another are ignored */
  engine: string;
  /** JSON diff counts */
  counts: string;
  summary: string;
}

/** How many earlier countings of a pair are looked at: one per engine version, at most. */
const EARLIER_KEPT = 10;

export class DiffSummaries {
  constructor(private readonly sql: Connection) {}

  /**
   * What earlier countings stored for the two, the latest first (at most EARLIER_KEPT): shown
   * until they are compared again, if one has the shape counts have now.
   */
  earlier(aBlob: string, bBlob: string): Array<Pick<DiffSummaryRow, 'counts' | 'summary'>> {
    return this.sql.all(
      'SELECT counts, summary FROM diff_summaries WHERE a_blob = ? AND b_blob = ? ORDER BY rowid DESC LIMIT ?',
      aBlob,
      bBlob,
      EARLIER_KEPT,
    );
  }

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
      row.aBlob,
      row.bBlob,
      row.engine,
      row.counts,
      row.summary,
    );
  }
}
