/**
 * The metadata database: who changed what, reviews, comments, checks, the
 * activity feed. File contents are not here, only their SHA-256 (see
 * ../blobs). Each table has a module in ./tables that holds its row type and
 * every query on it; `Db` gathers them.
 */
import { IdempotencyKeys } from './tables/idempotency-keys';
import { ServerLock } from './tables/server-lock';
import { Connection } from './connection';
import { migrate } from './migrate';
import { MIGRATIONS } from './migrations';
import { ApiTokens } from './tables/api-tokens';
import { AuditEvents } from './tables/audit-events';
import { ChangeRequests, Reviewers } from './tables/change-requests';
import { CheckRuns } from './tables/check-runs';
import { Comments } from './tables/comments';
import { DefaultReviewers } from './tables/default-reviewers';
import { RowKeys } from './tables/row-keys';
import { PlacedCopies } from './tables/placed-copies';
import { DiffSummaries } from './tables/diff-summaries';
import { Drafts } from './tables/drafts';
import { EmailOutbox } from './tables/email-outbox';
import { Events } from './tables/events';
import { Files } from './tables/files';
import { Instance } from './tables/instance';
import { InstanceKeys } from './tables/instance-keys';
import { Invitations } from './tables/invitations';
import { KeyOutputs } from './tables/key-outputs';
import { Members } from './tables/members';
import { Merges } from './tables/merges';
import { Notifications } from './tables/notifications';
import { PasswordResets } from './tables/password-resets';
import { Reviews } from './tables/reviews';
import { Sessions } from './tables/sessions';
import { Users } from './tables/users';
import { Versions } from './tables/versions';
import { WebhookDeliveries, Webhooks } from './tables/webhooks';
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
  readonly sessions: Sessions;
  readonly apiTokens: ApiTokens;
  readonly passwordResets: PasswordResets;
  readonly members: Members;
  readonly invitations: Invitations;
  readonly instanceKeys: InstanceKeys;
  readonly instance: Instance;
  readonly audit: AuditEvents;
  readonly defaultReviewers: DefaultReviewers;
  readonly rowKeys: RowKeys;
  readonly placedCopies: PlacedCopies;
  readonly idempotency: IdempotencyKeys;
  readonly serverLock: ServerLock;
  readonly notifications: Notifications;
  readonly emailOutbox: EmailOutbox;
  readonly webhooks: Webhooks;
  readonly deliveries: WebhookDeliveries;

  private constructor(private readonly sql: Connection) {
    this.users = new Users(sql);
    this.sessions = new Sessions(sql);
    this.apiTokens = new ApiTokens(sql);
    this.passwordResets = new PasswordResets(sql);
    this.members = new Members(sql);
    this.invitations = new Invitations(sql);
    this.instanceKeys = new InstanceKeys(sql);
    this.instance = new Instance(sql);
    this.audit = new AuditEvents(sql);
    this.defaultReviewers = new DefaultReviewers(sql);
    this.rowKeys = new RowKeys(sql);
    this.placedCopies = new PlacedCopies(sql);
    this.idempotency = new IdempotencyKeys(sql);
    this.serverLock = new ServerLock(sql);
    this.notifications = new Notifications(sql);
    this.emailOutbox = new EmailOutbox(sql);
    this.webhooks = new Webhooks(sql);
    this.deliveries = new WebhookDeliveries(sql);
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
   * `migrated` is told which migrations were applied, if any.
   */
  static open(file: string, migrated?: (versions: number[]) => void): Db {
    const sql = new Connection(file);
    try {
      const applied = migrate(sql, MIGRATIONS);
      migrated?.(applied);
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

  /**
   * Run `fn` in a transaction that takes the write lock first, so what it
   * reads cannot change before it writes, even from another process: for a
   * check and the write it allows (first-run setup, accepting an invitation).
   */
  immediate<T>(fn: () => T): T {
    return this.sql.immediate(fn);
  }

  /** Whether the database answers a query. */
  ping(): boolean {
    try {
      return this.sql.get<{ one: number }>('SELECT 1 AS one')?.one === 1;
    } catch {
      return false;
    }
  }

  close(): void {
    this.sql.close();
  }
}
