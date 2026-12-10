/**
 * The table of who may do what in a workspace, written from the policy
 * itself (`WORKSPACE_ACTIONS`) into docs/security.md between two markers, so
 * the document cannot drift from the code. `npm run docs:tables` writes it;
 * tests/server/policy-table.test.ts fails when it is stale.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { format, resolveConfig } from 'prettier';
import { WORKSPACE_ACTIONS } from '../../src/server/auth/policy';
import type { WorkspaceAction, WorkspaceRole } from '../../src/shared/api/members';
import { root } from './openapi-file';

export const SECURITY_DOC = 'docs/security.md';
const START = '<!-- policy-table:start (written by npm run docs:tables) -->';
const END = '<!-- policy-table:end -->';

const ROLES: readonly WorkspaceRole[] = ['owner', 'editor', 'reviewer', 'viewer'];

/** What each action covers, in words. The roles come from the policy. */
const MEANING: Record<WorkspaceAction, string> = {
  read: 'See files, versions, diffs, drafts, change requests, comments and evidence packs',
  comment: 'Comment and reply on change requests',
  review: 'Approve or request changes; be asked to review',
  contribute:
    'Upload files; start drafts and add versions, open, close and reopen change requests (their own; owners anyone’s); report checks on any change request',
  merge: 'Merge a change request that meets the rules (owners only when the workspace says so)',
  manage: 'Lock and tag versions, choose key outputs and default reviewers',
  administer: 'Change settings and rules, members, invitations and webhooks',
};

export function policyTable(): string {
  const header = `| Action | What it covers | ${ROLES.map((r) => r[0].toUpperCase() + r.slice(1)).join(' | ')} |`;
  const rule = `| --- | --- | ${ROLES.map(() => ':-:').join(' | ')} |`;
  const rows = (Object.keys(WORKSPACE_ACTIONS) as WorkspaceAction[]).map(
    (action) =>
      `| \`${action}\` | ${MEANING[action]} | ${ROLES.map((role) => (WORKSPACE_ACTIONS[action].includes(role) ? 'yes' : '')).join(' | ')} |`,
  );
  return [header, rule, ...rows].join('\n');
}

/** docs/security.md as it should be: the table put between its markers, and formatted. */
export async function securityDocText(): Promise<string> {
  const file = path.join(root(), SECURITY_DOC);
  const current = readFileSync(file, 'utf8');
  const start = current.indexOf(START);
  const end = current.indexOf(END);
  if (start < 0 || end < start) throw new Error(`${SECURITY_DOC} has no policy-table markers`);
  const text = `${current.slice(0, start + START.length)}\n\n${policyTable()}\n\n${current.slice(end)}`;
  return format(text, { ...(await resolveConfig(file)), filepath: file });
}
