/**
 * Which server holds the data folder (serve.ts): its start, where it runs,
 * how many heartbeats it has given, and when it last said so by its own
 * clock (for people to read, never to decide by). One row, or none.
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
  /** counted up by each heartbeat: the holder is alive while it moves */
  beats: number;
}

export class ServerLock {
  constructor(private readonly sql: Connection) {}

  holder(): LockHolder | undefined {
    return this.sql.get<LockHolder>(
      `SELECT start, host, pid, started_at AS startedAt, seen_at AS seenAt, beats
       FROM server_lock WHERE slot = 'server'`,
    );
  }

  /** Hold the folder as `server`, whoever held it before. */
  take(server: ServerStart, now: number): void {
    this.sql.run(
      `INSERT INTO server_lock (slot, start, host, pid, started_at, seen_at, beats)
       VALUES ('server', ?, ?, ?, ?, ?, 0)
       ON CONFLICT (slot) DO UPDATE SET start = excluded.start, host = excluded.host,
         pid = excluded.pid, started_at = excluded.started_at, seen_at = excluded.seen_at, beats = 0`,
      server.start,
      server.host,
      server.pid,
      now,
      now,
    );
  }

  /** The heartbeat, counted: false when another start holds the folder now. */
  beat(start: string, now: number): boolean {
    return (
      this.sql.run(
        "UPDATE server_lock SET seen_at = ?, beats = beats + 1 WHERE slot = 'server' AND start = ?",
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
