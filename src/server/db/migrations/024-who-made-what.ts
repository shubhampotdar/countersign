/**
 * Who made each account and workspace, so the engine's share goes to whoever is responsible for
 * them (auth/responsible.ts): the account that invited a person, null for one an administrator or
 * the setup made; the account that created a workspace, null for one the seed made. Filled from
 * the audit log for what was made before this.
 */
import type { Migration } from '../migrate';

export const whoMadeWhat: Migration = {
  version: 24,
  name: 'who invited each account and created each workspace',
  up: `
ALTER TABLE users ADD COLUMN invited_by TEXT REFERENCES users(id);
ALTER TABLE workspaces ADD COLUMN created_by TEXT REFERENCES users(id);
CREATE INDEX idx_workspaces_created_by ON workspaces (created_by);
UPDATE workspaces SET created_by = (
  SELECT e.actor_id FROM audit_events e
  WHERE e.action = 'workspace-created' AND e.target_type = 'workspace'
    AND e.target_id = CAST(workspaces.id AS TEXT)
    AND e.actor_id IN (SELECT id FROM users)
  ORDER BY e.id LIMIT 1
);
UPDATE users SET invited_by = (
  SELECT json_extract(accepted.detail, '$.invitedBy')
  FROM audit_events made
  JOIN audit_events accepted
    ON accepted.action = 'invitation-accepted' AND accepted.actor_id = made.actor_id
    AND accepted.target_id = CAST(json_extract(made.detail, '$.invitation') AS TEXT)
  WHERE made.action = 'account-created' AND made.actor_id = users.id
    AND json_extract(made.detail, '$.invitation') IS NOT NULL
    AND json_extract(accepted.detail, '$.invitedBy') IN (SELECT id FROM users)
  ORDER BY made.id LIMIT 1
);
`,
};
