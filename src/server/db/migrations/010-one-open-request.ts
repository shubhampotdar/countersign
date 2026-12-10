/**
 * One open change request per draft, held by the database as well as the
 * code: two open on one draft could both merge it. And the approvals as they
 * stood when a merge was recorded, for the evidence pack.
 */
import type { Migration } from '../migrate';

const NOW = "strftime('%Y-%m-%dT%H:%M:%fZ', 'now')";

/**
 * Where an older database has two open on one draft, the newer stays open
 * and the older is closed, on the record: on its timeline, by no one, saying
 * the upgrade closed it and why, and in the audit log.
 */
export const CLOSE_EXTRA_OPEN_REQUESTS = `
CREATE TEMP TABLE upgrade_closed AS
SELECT older.id, older.workspace_id, older.file_id, older.number, older.title, kept.number AS kept_number
  FROM change_requests older
  JOIN change_requests kept
    ON kept.id = (SELECT MAX(id) FROM change_requests WHERE status = 'open' AND draft_id = older.draft_id)
 WHERE older.status = 'open' AND older.id <> kept.id;
INSERT INTO events (workspace_id, file_id, cr_id, type, actor_id, data, created_at)
SELECT workspace_id, file_id, id, 'cr.closed', NULL,
       json_object('note', 'Closed by an upgrade: #' || kept_number
         || ' is open on the same draft, and a draft may have only one open change request.'),
       ${NOW}
  FROM upgrade_closed;
INSERT INTO audit_events (at, actor_id, actor_name, action, target_type, target_id, target_label, workspace_id, detail)
SELECT ${NOW}, NULL, NULL, 'request-closed-by-upgrade', 'change-request', CAST(id AS TEXT),
       '#' || number || ' ' || title, workspace_id,
       json_object('reason', 'one_open_request_per_draft', 'keptOpen', kept_number)
  FROM upgrade_closed;
UPDATE change_requests SET status = 'closed', updated_at = ${NOW}
 WHERE id IN (SELECT id FROM upgrade_closed);
DROP TABLE upgrade_closed;
`;

export const oneOpenRequest: Migration = {
  version: 10,
  name: 'one open change request per draft, approvals at merge',
  up: `${CLOSE_EXTRA_OPEN_REQUESTS}
CREATE UNIQUE INDEX idx_change_requests_one_open ON change_requests (draft_id) WHERE status = 'open';
ALTER TABLE merges ADD COLUMN approvals TEXT;
`,
};
