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

/** Working codename. Change it here and everywhere follows. */
export const APP_NAME = 'Countersign';
export const APP_TAGLINE = 'Change requests and review for spreadsheets and documents';

export const T = {
  workspace: 'Workspace',
  workspaces: 'Workspaces',
  main: 'Main',
  mainLong: 'Main (agreed version)',
  draft: 'Draft',
  drafts: 'Drafts',
  startDraft: 'Start a draft',
  version: 'Version',
  versions: 'Versions',
  addVersion: 'Upload a new version',
  changeRequest: 'Change request',
  changeRequests: 'Change requests',
  openChangeRequest: 'Ask for review',
  merge: 'Merge into Main',
  merged: 'Merged',
  startingPoint: 'starting point',
  conflict: 'Conflict',
  conflicts: 'Conflicts',
  check: 'Check',
  checks: 'Checks',
  approve: 'Approve',
  requestChanges: 'Request changes',
  release: 'Release',
  lastChangedBy: 'Last changed by',
  input: 'Input changed',
  formula: 'Formula changed',
  recalc: 'Recalculated',
  format: 'Formatting',
  rowInserted: 'Row inserted',
  rowDeleted: 'Row deleted',
  colInserted: 'Column inserted',
  colDeleted: 'Column deleted',
} as const;

export const ROLE_HINT: Record<string, string> = {
  analyst: 'Builds and updates the model',
  associate: 'Reviews models and drafts documents',
  vp: 'Approves changes to deal files',
  gc: 'Approves changes to legal documents',
};
