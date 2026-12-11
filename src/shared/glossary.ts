/**
 * Every user-facing product term lives here so the vocabulary can be changed in
 * one place. The UI speaks to finance and legal teams, not developers: no
 * "branch", "commit", "pull request", "HEAD", "rebase" or "SHA".
 *
 *   git / GitHub term  ->  what users see
 *   repository         ->  Workspace
 *   main branch        ->  Main (the agreed, protected copy)
 *   branch             ->  Draft
 *   commit             ->  Version
 *   pull request       ->  Change request
 *   merge              ->  Merge into Main
 *   merge base         ->  Starting point
 *   merge conflict     ->  Conflict ("needs a decision")
 *   CI check           ->  Check
 *   tag                ->  Release
 *   blame              ->  Last changed by
 */

/** The product name. Change it here and everywhere follows. */
export const APP_NAME = 'Countersign';
export const APP_TAGLINE = 'Change requests and review for spreadsheets and documents';

export const T = {
  workspaces: 'Workspaces',
  main: 'Main',
  draft: 'Draft',
  drafts: 'Drafts',
  startDraft: 'Start a draft',
  versions: 'Versions',
  addVersion: 'Upload a new version',
  changeRequest: 'Change request',
  changeRequests: 'Change requests',
  openChangeRequest: 'Ask for review',
  merge: 'Merge into Main',
  startingPoint: 'starting point',
  checks: 'Checks',
  approve: 'Approve',
  requestChanges: 'Request changes',
  lastChangedBy: 'Last changed by',
  input: 'Input changed',
  formula: 'Formula changed',
  recalc: 'Recalculated',
  format: 'Formatting',
  rowInserted: 'Row inserted',
  rowAdded: 'Row added at the end',
  rowDeleted: 'Row deleted',
  colInserted: 'Column inserted',
  colAdded: 'Column added at the end',
  colDeleted: 'Column deleted',
} as const;

/** A workspace role in words: its name with an article, and what it lets a person do (D8). */
export const WORKSPACE_ROLE: Record<
  'owner' | 'editor' | 'reviewer' | 'viewer',
  { aName: string; can: string }
> = {
  owner: { aName: 'an owner', can: 'manage the workspace, its members and its rules' },
  editor: { aName: 'an editor', can: 'start drafts and open change requests' },
  reviewer: { aName: 'a reviewer', can: 'comment on and review change requests' },
  viewer: { aName: 'a viewer', can: 'read its files and change requests' },
};
