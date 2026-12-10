/**
 * What this database is, for life (D9): the demo's sample data, which the
 * demo's seed marks as it makes it, or a real instance, which has no mark.
 * And the instance's settings.
 */
import type { Connection } from '../connection';
import { timestamp } from '../time';

/** The instance's settings, each a row beside `kind` (admin.ts in the contract). */
export type InstanceSettingName = 'workspace-creation';

export class Instance {
  constructor(private readonly sql: Connection) {}

  /** Whether the demo's seed made this database. */
  isDemo(): boolean {
    return (
      this.sql.get<{ value: string }>("SELECT value FROM instance WHERE name = 'kind'")?.value ===
      'demo'
    );
  }

  /** An instance setting, as stored; undefined when it was never set. */
  setting(name: InstanceSettingName): string | undefined {
    return this.sql.get<{ value: string }>('SELECT value FROM instance WHERE name = ?', name)
      ?.value;
  }

  setSetting(name: InstanceSettingName, value: string): void {
    this.sql.run(
      `INSERT INTO instance (name, value, created_at) VALUES (?, ?, ?)
       ON CONFLICT (name) DO UPDATE SET value = excluded.value`,
      name,
      value,
      timestamp(),
    );
  }

  /**
   * Mark a new, empty database as the demo's. Refused once anyone is in it,
   * so a real instance can never be turned into a demo.
   */
  markDemo(): void {
    this.sql.tx(() => {
      if (this.sql.scalar('SELECT COUNT(*) AS n FROM users') > 0)
        throw new Error('Only a new, empty database can be made the demo’s.');
      this.sql.run(
        "INSERT INTO instance (name, value, created_at) VALUES ('kind', 'demo', ?)",
        timestamp(),
      );
    });
  }
}
