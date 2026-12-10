/**
 * Which server holds the data folder (serve.ts): its start, where it runs,
 * and when it was last seen, in milliseconds. One row, or none.
 */
import type { Connection } from '../connection';

export interface ServerStart {
  /** one per start of a server, never reused */
  start: string;
  host: string;
  pid: number;
}

export interface LockHolder extends ServerStart {
  startedAt: number;
  seenAt: number;
}

export class ServerLock {
  constructor(private readonly sql: Connection) {}

  holder(): LockHolder | undefined {
    return this.sql.get<LockHolder>(
      `SELECT start, host, pid, started_at AS startedAt, seen_at AS seenAt
       FROM server_lock WHERE slot = 'server'`,
    );
  }

  /** Hold the folder as `server`, whoever held it before. */
  take(server: ServerStart, now: number): void {
    this.sql.run(
      `INSERT INTO server_lock (slot, start, host, pid, started_at, seen_at)
       VALUES ('server', ?, ?, ?, ?, ?)
       ON CONFLICT (slot) DO UPDATE SET start = excluded.start, host = excluded.host,
         pid = excluded.pid, started_at = excluded.started_at, seen_at = excluded.seen_at`,
      server.start,
      server.host,
      server.pid,
      now,
      now,
    );
  }

  /** The heartbeat: false when another start holds the folder now. */
  beat(start: string, now: number): boolean {
    return (
      this.sql.run(
        "UPDATE server_lock SET seen_at = ? WHERE slot = 'server' AND start = ?",
        now,
        start,
      ).changes > 0
    );
  }

  /** Let the folder go, if `start` still holds it. */
  release(start: string): void {
    this.sql.run("DELETE FROM server_lock WHERE slot = 'server' AND start = ?", start);
  }
}
