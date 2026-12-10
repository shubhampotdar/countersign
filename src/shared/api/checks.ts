/**
 * External checks (D20): another system (a test runner, a reconciliation
 * job, a model validator) reports a named check on a version of a change
 * request, the way commit statuses work on a pull request. Reported checks
 * show beside the built-in ones, and a workspace can name the checks that
 * must have passed on the version under review before it can be merged
 * (`requiredChecks` in its settings).
 *
 * Reporting needs a role that may contribute (editors and owners) on any
 * change request of the workspace, so a system reports with an API token
 * (write scope) of a person or service account that is an editor. Reporting the same name on the same version again
 * replaces the earlier report: `running` first, then the result.
 */
import { z } from 'zod';
import { CheckName, Id, IdParam } from './common';
import { CheckRun } from './change-requests';
import { endpoint } from './endpoint';

export { CheckName, MAX_REQUIRED_CHECKS } from './common';

/** `running` while it works; the other three are results. `neutral` neither passes nor fails a required check: it blocks until it passes. */
export const ReportedCheckStatus = z.enum(['running', 'passed', 'failed', 'neutral']);
export type ReportedCheckStatus = z.infer<typeof ReportedCheckStatus>;

export const ReportCheckBody = z.strictObject({
  name: CheckName,
  status: ReportedCheckStatus,
  /** one or two sentences shown under the check */
  summary: z.string().trim().max(1000).default(''),
  /** where to see the full result; an http or https URL */
  detailsUrl: z
    .string()
    .trim()
    .max(2000)
    .pipe(z.url({ protocol: /^https?$/, error: 'must be an http or https URL' }))
    .nullable()
    .default(null),
  /**
   * the version of the draft the result is for; by default the newest. A
   * report on an older version is kept but does not count for the newer one.
   */
  versionId: Id.optional(),
});
export type ReportCheckBody = z.infer<typeof ReportCheckBody>;

export const reportCheck = endpoint({
  method: 'POST',
  path: '/change-requests/:id/checks',
  summary: 'Report a named check on a version of a change request',
  access: 'user',
  params: z.object({ id: IdParam }),
  body: ReportCheckBody,
  response: CheckRun,
});
