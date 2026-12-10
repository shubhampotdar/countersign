/**
 * One open change request per draft, held by the database as well as the
 * code: two open on one draft could both merge it. Where an older database
 * has two, the newer stays open and the older is closed. And the approvals
 * as they stood when a merge was recorded, for the evidence pack.
 */
import type { Migration } from '../migrate';

export const oneOpenRequest: Migration = {
  version: 10,
  name: 'one open change request per draft, approvals at merge',
  up: `
UPDATE change_requests SET status = 'closed'
 WHERE status = 'open'
   AND id NOT IN (SELECT MAX(id) FROM change_requests WHERE status = 'open' GROUP BY draft_id);
CREATE UNIQUE INDEX idx_change_requests_one_open ON change_requests (draft_id) WHERE status = 'open';
ALTER TABLE merges ADD COLUMN approvals TEXT;
`,
};
