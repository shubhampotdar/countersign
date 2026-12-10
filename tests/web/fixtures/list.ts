/** The saved server responses the component tests use, each with the endpoint that answered it. */
import type { EndpointSpec } from '../../../src/shared/api';
import { evidence, changeRequests, files, workspaces } from '../../../src/shared/api';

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
];
