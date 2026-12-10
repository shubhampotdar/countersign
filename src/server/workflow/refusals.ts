/**
 * A merge refused because the file it would write fails its self-check, in
 * the server's words: the merge preview's blocker and the merge's refusal say
 * the same, naming the first problems and what to do.
 */
import type { FileKind, SelfCheckResult } from '../../engine';

/** At most this many problems are named; the rest are counted. */
const SHOWN = 3;

const APP: Record<FileKind, string> = { xlsx: 'Excel', docx: 'Word' };

const OPENING = 'The merged file fails its self-check: ';

/** Whether a blocker is the self-check's, which the merge refuses with its own reason. */
export const isSelfCheckRefusal = (blocker: string): boolean => blocker.startsWith(OPENING);

/**
 * "The merged file fails its self-check: A; B; C, and 2 more. Main is not
 * changed.", then one piece of advice: the engine's way through, when it has
 * one for what made the file fail (a change it cannot merge yet), or else
 * ours. A draft started from Main as it is merges as its own file, byte for
 * byte, with no writing to check.
 */
export function selfCheckRefusal(
  check: Pick<SelfCheckResult, 'residue' | 'wayThrough'>,
  kind: FileKind,
): string {
  const { residue } = check;
  const named = residue.slice(0, SHOWN).map((problem) => problem.trim().replace(/\.$/, ''));
  const more = residue.length > SHOWN ? `, and ${residue.length - SHOWN} more` : '';
  const advice =
    check.wayThrough?.trim() ||
    `To merge these changes, start a new draft from Main as it is now, make the same changes there in ${APP[kind]}, ` +
      'and upload the result: with nothing new on Main since, it merges as that file, byte for byte.';
  return `${OPENING}${named.join('; ')}${more}. Main is not changed. ${advice}`;
}
