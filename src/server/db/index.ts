/**
 * The metadata database: who changed what, reviews, comments, checks, the
 * activity feed. File contents are not here, only their SHA-256 (see
 * ../blobs). Each table has a module in ./tables that holds its row type and
 * every query on it; `Db` gathers them.
 */
import { Connection } from './connection';
import { migrate } from './migrate';
import { MIGRATIONS } from './migrations';
import { ChangeRequests, Reviewers } from './tables/change-requests';
import { CheckRuns } from './tables/check-runs';
import { Comments } from './tables/comments';
import { DiffSummaries } from './tables/diff-summaries';
import { Drafts } from './tables/drafts';
import { Events } from './tables/events';
import { Files } from './tables/files';
import { KeyOutputs } from './tables/key-outputs';
import { Merges } from './tables/merges';
import { Reviews } from './tables/reviews';
import { Users } from './tables/users';
import { Versions } from './tables/versions';
import { Workspaces } from './tables/workspaces';
import { timestamp } from './time';

/** The database file inside the data folder. */
export const DATABASE_FILE = 'countersign.db';

export class Db {
  readonly users: Users;
  readonly workspaces: Workspaces;
  readonly files: Files;
  readonly drafts: Drafts;
  readonly versions: Versions;
  readonly changeRequests: ChangeRequests;
  readonly reviewers: Reviewers;
  readonly reviews: Reviews;
  readonly comments: Comments;
  readonly events: Events;
  readonly checkRuns: CheckRuns;
  readonly merges: Merges;
  readonly keyOutputs: KeyOutputs;
  readonly diffSummaries: DiffSummaries;

  private constructor(private readonly sql: Connection) {
    this.users = new Users(sql);
    this.workspaces = new Workspaces(sql);
    this.files = new Files(sql);
    this.drafts = new Drafts(sql);
    this.versions = new Versions(sql);
    this.changeRequests = new ChangeRequests(sql);
    this.reviewers = new Reviewers(sql);
    this.reviews = new Reviews(sql);
    this.comments = new Comments(sql);
    this.events = new Events(sql);
    this.checkRuns = new CheckRuns(sql);
    this.merges = new Merges(sql);
    this.keyOutputs = new KeyOutputs(sql);
    this.diffSummaries = new DiffSummaries(sql);
  }

  /**
   * Open (or create) a database and bring its schema up to date. `file` is a
   * path, or `:memory:` for one that lives as long as the object (tests).
   */
  static open(file: string): Db {
    const sql = new Connection(file);
    try {
      migrate(sql, MIGRATIONS);
    } catch (e) {
      sql.close();
      throw e;
    }
    return new Db(sql);
  }

  /** The time records are stamped with. */
  now(): string {
    return timestamp();
  }

  /** Run `fn` in one transaction: all of its writes happen, or none. */
  tx<T>(fn: () => T): T {
    return this.sql.tx(fn);
  }

  close(): void {
    this.sql.close();
  }
}
