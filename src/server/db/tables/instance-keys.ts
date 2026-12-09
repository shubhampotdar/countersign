/** This installation's own secrets, each made once and then kept. */
import { randomBytes } from 'node:crypto';
import type { Connection } from '../connection';
import { timestamp } from '../time';

/** 256 bits, as base64. */
const KEY_BYTES = 32;

export type InstanceKeyName = 'stamp-hmac';

export class InstanceKeys {
  constructor(private readonly sql: Connection) {}

  /** The key named `name`, made the first time it is asked for. */
  get(name: InstanceKeyName): string {
    return this.sql.tx(() => {
      const row = this.sql.get<{ value: string }>(
        'SELECT value FROM instance_keys WHERE name = ?',
        name,
      );
      if (row) return row.value;
      const value = randomBytes(KEY_BYTES).toString('base64');
      this.sql.run(
        'INSERT INTO instance_keys (name, value, created_at) VALUES (?,?,?)',
        name,
        value,
        timestamp(),
      );
      return value;
    });
  }

  /**
   * Set a key before anything has used it. Only the demo's seed does this
   * (src/server/demo/data.ts): its stamp key is fixed, so the committed sample
   * files verify against every freshly seeded demo database. Refused on a
   * database not marked as the demo's, so a real instance never has it.
   */
  preset(name: InstanceKeyName, value: string): void {
    const kind = this.sql.get<{ value: string }>("SELECT value FROM instance WHERE name = 'kind'");
    if (kind?.value !== 'demo') throw new Error('Only the demo’s database has a preset key.');
    this.sql.run(
      'INSERT INTO instance_keys (name, value, created_at) VALUES (?,?,?)',
      name,
      value,
      timestamp(),
    );
  }
}
