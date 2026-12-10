/** The saved server responses the component tests use, each with the endpoint that answered it. */
import type { EndpointSpec } from '../../../src/shared/api';
import {
  changeRequests,
  drafts,
  evidence,
  files,
  versions,
  workspaces,
} from '../../../src/shared/api';

export interface Fixture {
  /** next to this module */
  file: string;
  /** what was asked of the server, without /api */
  path: string;
  endpoint: EndpointSpec;
}

export const FIXTURES: readonly Fixture[] = [
  { file: './bootstrap.json', path: '/bootstrap', endpoint: workspaces.getBootstrap },
  { file: './workspaces-1.json', path: '/workspaces/1', endpoint: workspaces.getWorkspace },
  { file: './files-1.json', path: '/files/1', endpoint: files.getFile },
  {
    file: './change-requests-5.json',
    path: '/change-requests/5',
    endpoint: changeRequests.getChangeRequest,
  },
  {
    file: './change-requests-20-evidence.json',
    path: '/change-requests/20/evidence',
    endpoint: evidence.getEvidence,
  },
  { file: './versions-14-view.json', path: '/versions/14/view', endpoint: versions.viewVersion },
  { file: './files-1-since-1.json', path: '/files/1/since/1', endpoint: versions.changesSince },
  { file: './drafts-5.json', path: '/drafts/5', endpoint: drafts.getDraft },
  {
    file: './change-requests-search.json',
    path: '/change-requests',
    endpoint: workspaces.searchChangeRequests,
  },
];
