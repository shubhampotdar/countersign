/**
 * A merge preview answered as the server answers it: worked out for the decisions the page sent
 * (their token), and ready only when every conflict is decided, nothing blocks the merge and the
 * merged file is not still being checked.
 */
import { isDecided } from '../../src/web/pages/merge/decisions';
import { decisionsToken, type MergePreview } from '../../src/shared/api/change-requests';
import type { FakeCall } from './fake-api';

/** What the server counts from the decisions it was sent, which a fixture may give or leave to it. */
type Counted = 'conflictsFrom' | 'conflictCount' | 'decided' | 'gone' | 'goneCount';

/**
 * A preview without what the server works out from the decisions it was sent. Left out, the
 * conflicts are all there are (one page from the first), `decided` counts those decided, and no
 * decision sent is for a conflict that went away (`gone`).
 */
export type PreviewParts = Omit<MergePreview, 'decisions' | 'ready' | Counted> &
  Partial<Pick<MergePreview, Counted>>;

function decisionsSent(call: FakeCall): Record<string, string> {
  const body = call.body as { resolutions?: Record<string, string> } | undefined;
  return body?.resolutions ?? {};
}

/** The preview as it answers the decisions sent: their token, and whether it is ready. */
export function forDecisions(
  parts: PreviewParts,
  resolutions: Record<string, string>,
): MergePreview {
  const conflictCount = parts.conflictCount ?? parts.conflicts.length;
  const decided =
    parts.decided ??
    parts.conflicts.filter((conflict) => isDecided(resolutions[conflict.id])).length;
  return {
    ...parts,
    conflictsFrom: parts.conflictsFrom ?? 0,
    gone: parts.gone ?? [],
    goneCount: parts.goneCount ?? parts.gone?.length ?? 0,
    conflictCount,
    decided,
    decisions: decisionsToken(resolutions),
    ready: decided === conflictCount && parts.blockers.length === 0 && !parts.checkingMergedFile,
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
