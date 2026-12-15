/**
 * A merge preview answered as the server answers it: worked out for the decisions the page sent
 * (their token), and ready only when every conflict is decided, nothing blocks the merge and the
 * merged file is not still being checked.
 */
import { decisionsToken, type MergePreview } from '../../src/shared/api/change-requests';
import type { FakeCall } from './fake-api';

/** A preview without what the server works out from the decisions it was sent. */
export type PreviewParts = Omit<MergePreview, 'decisions' | 'ready'>;

function decisionsSent(call: FakeCall): Record<string, string> {
  const body = call.body as { resolutions?: Record<string, string> } | undefined;
  return body?.resolutions ?? {};
}

/** The preview as it answers the decisions sent: their token, and whether it is ready. */
export function forDecisions(
  parts: PreviewParts,
  resolutions: Record<string, string>,
): MergePreview {
  return {
    ...parts,
    decisions: decisionsToken(resolutions),
    ready:
      parts.conflicts.every((conflict) => conflict.id in resolutions) &&
      parts.blockers.length === 0 &&
      !parts.checkingMergedFile,
  };
}

/** An answer for `/merge-preview`: the parts (or a maker of them) for the decisions each call sends. */
export function previewAnswer(
  parts: PreviewParts | ((call: FakeCall) => PreviewParts | Response),
): (call: FakeCall) => MergePreview | Response {
  return (call) => {
    const made = typeof parts === 'function' ? parts(call) : parts;
    return made instanceof Response ? made : forDecisions(made, decisionsSent(call));
  };
}
