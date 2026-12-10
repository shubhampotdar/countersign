/** A workspace role in words, for lists and choices. */
import { WorkspaceRole } from '../../../../shared/api/members';

export const ROLE_WORDS: Record<WorkspaceRole, string> = {
  owner: 'Owner',
  editor: 'Editor',
  reviewer: 'Reviewer',
  viewer: 'Viewer',
};

/** Every role, most able first, as the contract lists them. */
export const ROLES: readonly WorkspaceRole[] = WorkspaceRole.options;

/**
 * The roles that may review, as the server's policy has it: a change request can ask only these
 * members for review, so only these are offered.
 */
export const REVIEWING_ROLES: ReadonlySet<WorkspaceRole> = new Set(['owner', 'editor', 'reviewer']);

/** The roles that may add versions, and so report checks a required check can be set to. */
export const CONTRIBUTING_ROLES: ReadonlySet<WorkspaceRole> = new Set(['owner', 'editor']);
