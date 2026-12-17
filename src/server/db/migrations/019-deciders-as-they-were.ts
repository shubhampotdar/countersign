/**
 * Who decided each conflict, as they were named: a merge now keeps its decider's name and
 * title with each decision, so evidence says what was true when it was decided and a rename
 * later changes none of it (a signed pack's digests stay right). Decisions kept before this
 * are given the names their deciders have now, the nearest there is; one whose decider is no
 * longer known, or that already has a name, is left as it is, and so is anything in a list
 * that is not a decision, each of its own type (json_each reads true and false as 1 and 0, so
 * they are written back by name). A list that is not JSON, or not a list, is passed over.
 */
import type { Migration } from '../migrate';

export const decidersAsTheyWere: Migration = {
  version: 19,
  name: 'deciders as they were',
  up: `
UPDATE merges SET decisions = (
  SELECT json_group_array(
    CASE
      WHEN d.type = 'text' THEN json_quote(d.value)
      WHEN d.type IN ('true', 'false') THEN json(d.type)
      WHEN d.type = 'object' AND u.id IS NOT NULL AND d.value ->> '$.decidedByName' IS NULL
        THEN json_set(d.value, '$.decidedByName', u.name, '$.decidedByTitle', u.title)
      ELSE json(d.value)
    END
    ORDER BY d.key
  )
  FROM json_each(merges.decisions) d
  LEFT JOIN users u ON u.id = CASE WHEN d.type = 'object' THEN d.value ->> '$.decidedBy' END
)
WHERE json_valid(decisions) AND json_type(decisions) = 'array';
UPDATE merge_decisions
  SET decision = json_set(decision, '$.decidedByName', u.name, '$.decidedByTitle', u.title)
  FROM users u
  WHERE json_valid(merge_decisions.decision) AND json_type(merge_decisions.decision) = 'object'
    AND u.id = merge_decisions.decision ->> '$.decidedBy'
    AND merge_decisions.decision ->> '$.decidedByName' IS NULL;
`,
};
