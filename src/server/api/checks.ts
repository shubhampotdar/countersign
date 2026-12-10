/** Routes for checks other systems report on a change request (D20). */
import * as api from '../../shared/api/checks';
import type { Workflow } from '../workflow';
import { anyChangeRequestAt, inWorkspace } from './access';
import { type Route, route } from './route';

export function checkRoutes(wf: Workflow): Route[] {
  return [
    // a CI system reports with an API token of an editor or owner: as for any change, the review
    // rules (approvals, required checks) decide the merge, not who reported
    route(
      api.reportCheck,
      inWorkspace('contribute', anyChangeRequestAt()),
      async ({ params, body, actor, onCommit, committed }) => {
        onCommit((run: unknown) => run);
        await wf.reportCheck(params.id, body, actor());
        return committed();
      },
      { writes: 'settles' },
    ),
  ];
}
