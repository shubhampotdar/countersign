/**
 * A failed self-check, as the server gives it: the problems it found (the first few, then how many
 * more, as the merge's own refusal says them) and, when the engine had one, the way through. The
 * engine keeps its advice apart from the problems, so the first problem is never the advice.
 */
import type { ReactElement } from 'react';

/** As many problems as the server's refusal names before it counts the rest. */
const SHOWN = 3;

/**
 * "A; B; C, and 2 more." then the way through when there is one: for a sentence (the timeline,
 * the audit trail, a refused attempt).
 */
export function failureText(
  residue: readonly string[],
  wayThrough?: string,
  /** how many problems in all, when `residue` holds only the first of them */
  count = residue.length,
): string {
  const named = residue.slice(0, SHOWN).map((problem) => problem.trim().replace(/\.$/, ''));
  const all = Math.max(count, residue.length);
  const more = all > named.length ? `, and ${all - named.length} more` : '';
  const way = wayThrough?.trim() ? ` ${wayThrough.trim()}` : '';
  return `${named.join('; ')}${more}.${way}`;
}

/** The problems as a list, then the way through when there is one. */
export function SelfCheckProblems({
  residue,
  wayThrough,
}: {
  residue: readonly string[];
  wayThrough?: string;
}): ReactElement {
  const rest = residue.length - SHOWN;
  return (
    <>
      <ul className="small mt-sm" aria-label="What the self-check found">
        {residue.slice(0, SHOWN).map((problem) => (
          <li key={problem}>{problem}</li>
        ))}
        {rest > 0 ? <li className="muted">and {rest} more</li> : null}
      </ul>
      {wayThrough?.trim() ? <p className="small mt-sm">{wayThrough}</p> : null}
    </>
  );
}
