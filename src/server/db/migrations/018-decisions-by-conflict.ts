/**
 * A merge's decisions, one row each, by conflict: one decided conflict is read
 * on its own (`GET /change-requests/:id/conflicts/:conflictId`) rather than by
 * parsing every decision the merge kept, megabytes at tens of thousands of
 * conflicts. The merge row keeps its list as before; merges recorded before
 * this are copied in from it. A list that is not JSON, or not a list, is passed over, and
 * so is any entry of one that is not a decision with an id: the merge row keeps them.
 */
import type { Migration } from '../migrate';

export const decisionsByConflict: Migration = {
  version: 18,
  name: 'decisions by conflict',
  up: `
CREATE TABLE merge_decisions (
  merge_id INTEGER NOT NULL REFERENCES merges(id),
  conflict_id TEXT NOT NULL,
  decision TEXT NOT NULL,
  PRIMARY KEY (merge_id, conflict_id)
) WITHOUT ROWID;
INSERT OR IGNORE INTO merge_decisions (merge_id, conflict_id, decision)
  SELECT m.id, d.value ->> '$.id', d.value
  FROM merges m,
    json_each(CASE WHEN json_valid(m.decisions) AND json_type(m.decisions) = 'array'
      THEN m.decisions ELSE '[]' END) d
  WHERE m.ok = 1 AND CASE WHEN d.type = 'object' THEN d.value ->> '$.id' END IS NOT NULL;
`,
};
