/**
 * Indexes for every query a request makes, so none reads a whole table as an
 * instance grows. `tests/server/query-plans.test.ts` checks the plan of each.
 */
import type { Migration } from '../migrate';

export const indexes: Migration = {
  version: 5,
  name: 'indexes for every query',
  up: `
CREATE INDEX idx_files_workspace ON files (workspace_id, id);
CREATE INDEX idx_drafts_file ON drafts (file_id, id);
CREATE INDEX idx_versions_draft ON versions (draft_id, number);
CREATE INDEX idx_versions_main ON versions (file_id, number) WHERE draft_id IS NULL;
CREATE INDEX idx_versions_blob ON versions (blob);
CREATE INDEX idx_change_requests_workspace ON change_requests (workspace_id, id);
CREATE INDEX idx_change_requests_file ON change_requests (file_id, status);
CREATE INDEX idx_change_requests_draft ON change_requests (draft_id, id);
CREATE INDEX idx_events_workspace ON events (workspace_id, id);
CREATE INDEX idx_events_file ON events (file_id, id);
CREATE INDEX idx_key_outputs_file ON key_outputs (file_id, position);
CREATE INDEX idx_reviews_cr ON reviews (cr_id, id);
CREATE INDEX idx_merges_cr ON merges (cr_id, id);
CREATE INDEX idx_check_runs_cr ON check_runs (cr_id, version_id, check_key);
CREATE INDEX idx_audit_events_at ON audit_events (at);
CREATE INDEX idx_users_admins ON users (role) WHERE role = 'admin';
CREATE INDEX idx_users_sample ON users (sample) WHERE sample = 1;
`,
};
