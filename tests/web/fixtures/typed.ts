/** The saved responses, parsed with their endpoints' response schemas, so tests use them typed. */
import { workspaces } from '../../../src/shared/api';
import workspaceJson from './workspaces-1.json';

export const WORKSPACE_1 = workspaces.WorkspacePageData.parse(workspaceJson);
