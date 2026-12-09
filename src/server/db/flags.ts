/**
 * SQLite has no booleans: a yes-or-no column holds 0 or 1. Table modules read
 * rows that have one through a `FlagReader`, so everything above them, the API
 * included, sees `true` and `false`.
 */
import type { Connection, SqlValue } from './connection';

/** A row as stored, its flags 0 or 1. */
type Stored<T, K extends keyof T> = Omit<T, K> & Record<K, number>;

export class FlagReader<T extends object, K extends keyof T> {
  constructor(
    private readonly sql: Connection,
    private readonly flags: readonly K[],
  ) {}

  get(query: string, ...params: SqlValue[]): T | undefined {
    const row = this.sql.get<Stored<T, K>>(query, ...params);
    return row && this.convert(row);
  }

  all(query: string, ...params: SqlValue[]): T[] {
    return this.sql.all<Stored<T, K>>(query, ...params).map((row) => this.convert(row));
  }

  private convert(row: Stored<T, K>): T {
    const converted: Record<PropertyKey, unknown> = { ...row };
    for (const flag of this.flags) converted[flag] = row[flag] === 1;
    // every flag is now a boolean, as T declares it
    return converted as T;
  }
}
