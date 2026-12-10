/** The saved responses, parsed with their endpoints' response schemas, so tests use them typed. */
import { changeRequests, drafts, workspaces } from '../../../src/shared/api';
import type { WorkspacePageData } from '../../../src/shared/api/workspaces';
import changeRequestJson from './change-requests-5.json';
import workspaceJson from './workspaces-1.json';

export const WORKSPACE_1 = workspaces.WorkspacePageData.parse(workspaceJson);
export const CR_5 = changeRequests.ChangeRequestPageData.parse(changeRequestJson);

/** A draft's page, made of the saved change request's parts: the server's own answer is not saved. */
export const DRAFT_PAGE = drafts.DraftPageData.parse({
  access: CR_5.access,
  draft: CR_5.draft,
  file: CR_5.file,
  workspace: CR_5.workspace,
  versions: CR_5.versions,
  versionsNextCursor: null,
  base: CR_5.base,
  head: CR_5.head,
  cr: CR_5.cr,
  summary: CR_5.summary,
  counts: null,
  changesRefusal: null,
  impact: CR_5.impact,
  mainMoved: false,
  mainVersion: CR_5.main,
  users: CR_5.users,
});

/** The request counts a workspace page would carry for these requests, all of them loaded. */
export function totalsOf(
  requests: readonly { status: 'open' | 'merged' | 'closed' }[],
): Pick<WorkspacePageData['totals'], 'openRequests' | 'mergedRequests' | 'closedRequests'> {
  const count = (status: string): number => requests.filter((r) => r.status === status).length;
  return {
    openRequests: count('open'),
    mergedRequests: count('merged'),
    closedRequests: count('closed'),
  };
}
