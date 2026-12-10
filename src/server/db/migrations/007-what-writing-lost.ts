/**
 * What a writer could not keep, which reading the written file back cannot
 * know: parts it dropped and formulas written with their old value. Kept with
 * the merge and the version, with the checks run on the merged file. And who
 * has acted in a workspace, found by index, for the people a page names.
 */
import type { Migration } from '../migrate';

export const whatWritingLost: Migration = {
  version: 7,
  name: 'what writing lost, and checks at merge time',
  up: `
ALTER TABLE merges ADD COLUMN lost TEXT;
ALTER TABLE merges ADD COLUMN not_recalculated TEXT;
ALTER TABLE merges ADD COLUMN merge_checks TEXT;
ALTER TABLE versions ADD COLUMN not_recalculated TEXT;
CREATE INDEX idx_events_workspace_actor ON events (workspace_id, actor_id);
`,
};
