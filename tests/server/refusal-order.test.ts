/**
 * A refusal names the first reason that applies, in the order access is
 * decided: the role, then what the person owns, then whose request it is.
 * A viewer cannot change someone else's draft because viewers cannot change
 * files at all; telling them only owners may change another's draft would
 * suggest that their own would be fine.
 */
import { expect, it } from 'vitest';
import {
  type Actor,
  decide,
  OWN_REVIEW,
  type Resource,
  WORKSPACE_ACTIONS,
} from '../../src/server/auth/policy';
import type { WorkspaceRole } from '../../src/shared/api/members';

const actor = (role: WorkspaceRole): Actor => ({
  id: 'me',
  role: 'member',
  roleIn: () => role,
});
const workspace = (extra: Partial<Extract<Resource, { type: 'workspace' }>> = {}): Resource => ({
  type: 'workspace',
  id: 1,
  onlyOwnersMerge: false,
  ...extra,
});
const reason = (role: WorkspaceRole, action: Parameters<typeof decide>[1], extra = {}) =>
  decide(actor(role), action, workspace(extra))?.reason;

const CHANGE_FILES = 'only owners and editors can change files, drafts and change requests.';

it('tells a viewer or reviewer about their role first, on someone else’s draft too', () => {
  expect(WORKSPACE_ACTIONS.contribute).toEqual(['owner', 'editor']);
  for (const role of ['viewer', 'reviewer'] as const) {
    const own = reason(role, 'contribute', { authorId: 'me' });
    const theirs = reason(role, 'contribute', { authorId: 'someone' });
    expect(own).toBe(`You are a ${role} in this workspace; ${CHANGE_FILES}`);
    expect(theirs).toBe(own);
  }
});

it('tells an editor about ownership, since their role may change files', () => {
  expect(reason('editor', 'contribute', { authorId: 'someone' })).toBe(
    'You are an editor in this workspace; only its owners can change someone else’s draft or change request.',
  );
  expect(reason('editor', 'contribute', { authorId: 'me' })).toBeUndefined();
});

it('tells someone who may not review about their role before it is their own request', () => {
  expect(reason('viewer', 'review', { requestBy: 'me' })).toMatch(/^You are a viewer/);
  expect(reason('editor', 'review', { requestBy: 'me' })).toBe(OWN_REVIEW);
});
