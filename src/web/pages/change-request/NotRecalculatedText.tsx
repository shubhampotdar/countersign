/**
 * The server's words for checks that could not run because formulas were not recalculated, with
 * each cell they name linked to its place in the changes. The server says which cells and what
 * to do (let Excel recalculate the file), in a check's summary and in one merge blocker for all
 * such checks. Which cells those are, and where, comes from the checks' `details` (one finding per
 * cell); the words are only searched for those cells' names, never read for references.
 */
import { Fragment, type ReactElement } from 'react';
import { Link } from 'react-router-dom';
import type { CheckRun } from '../../../shared/api/change-requests';
import type { CheckFinding } from '../../../shared/api/engine';

/** "… could not run because 1 formula was not recalculated (Rent!B2). …" */
const NOT_RECALCULATED = /could not run because .* not recalculated \(/;

/** Whether these words are the server's for checks held up by formulas not recalculated. */
export const saysNotRecalculated = (words: string): boolean => NOT_RECALCULATED.test(words);

export const notRecalculatedCheck = (check: CheckRun): boolean =>
  check.status === 'not-run' && saysNotRecalculated(check.summary);

/** The cells left out of date that these checks list, each once, with the place to show it. */
export function staleCells(checks: readonly CheckRun[]): Map<string, CheckFinding> {
  const cells = new Map<string, CheckFinding>();
  for (const check of checks.filter(notRecalculatedCheck))
    for (const finding of check.details)
      if (finding.sheet && finding.addr) cells.set(finding.location, finding);
  return cells;
}

const escaped = (text: string): string => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

function cellLink(crId: number, cell: CheckFinding): ReactElement {
  const query = new URLSearchParams({ sheet: cell.sheet ?? '', addr: cell.addr ?? '' });
  return <Link to={`/cr/${crId}/changes?${query.toString()}`}>{cell.location}</Link>;
}

/** `words` as they are, with the cells listed in `cells` linked where the words name them. */
export function NotRecalculatedText({
  words,
  cells,
  crId,
}: {
  words: string;
  cells: ReadonlyMap<string, CheckFinding>;
  crId: number;
}): ReactElement {
  if (!saysNotRecalculated(words) || cells.size === 0) return <>{words}</>;
  // the longest name first, so "Rent!B12" is not taken for "Rent!B1"
  const names = [...cells.keys()].toSorted((a, b) => b.length - a.length).map(escaped);
  // split with a capturing group: the names are the odd pieces
  const pieces = words.split(new RegExp(`(${names.join('|')})`));
  return (
    <>
      {pieces.map((piece, i) => {
        const cell = i % 2 ? cells.get(piece) : undefined;
        return (
          // oxlint-disable-next-line react/no-array-index-key -- the pieces of one fixed text, in order
          <Fragment key={i}>{cell ? cellLink(crId, cell) : piece}</Fragment>
        );
      })}
    </>
  );
}
