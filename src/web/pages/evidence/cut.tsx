/**
 * What the record leaves out to stay a size anyone can open: long lists show their first
 * ENTRIES_SHOWN entries (`cut` names each with how many it has) and long values are cut short
 * (`clipped`). Both are said where they happen, so nothing cut passes for the whole, and a cut
 * list can be read to its end (more-entries.tsx).
 */
import type { ReactElement } from 'react';
import { Scissors } from 'lucide-react';
import type { EvidencePack } from '../../../shared/api/evidence';
import { CheckedLine, MoreButton } from './more-entries';

/** The record's lists by where `cut` names them, in the words of the sections that show them. */
const LIST_NAMES: Readonly<Record<string, string>> = {
  conflicts: 'conflicts decided',
  'whatChanged.cells': 'cells changed',
  'whatChanged.structural': 'rows, columns and sheets changed',
  'whatChanged.paragraphs': 'paragraphs changed',
  'whatChanged.items': 'items changed',
  'whatChanged.alsoDifferent': 'also different',
  'whatChanged.notices': 'what the comparison did not cover',
  'whatChanged.notRecalculated': 'formulas not recalculated',
  'merge.notices': 'merge notices',
  'merge.lost': 'what the merge lost',
  'merge.notRecalculated': 'formulas the merge did not recalculate',
};

/** A list's name for a person; one this page does not know is named by its place in the pack. */
function listName(path: string): string {
  return LIST_NAMES[path] ?? path;
}

/** "the first 200 of 1,234"; once every entry is fetched and shown, "all 1,234, shown here" */
function firstOf(shown: number, all: number): string {
  if (shown >= all) return `all ${all.toLocaleString('en')}, shown here`;
  return `the first ${shown.toLocaleString('en')} of ${all.toLocaleString('en')}`;
}

/** Every list the record cut, said once at its head. */
export function CutLists({
  cut,
  shownOf,
}: {
  cut: EvidencePack['cut'];
  /** how many entries the pack holds at a path */
  shownOf: (path: string) => number;
}): ReactElement | null {
  const lists = Object.entries(cut ?? {});
  if (lists.length === 0) return null;
  return (
    <div className="ev-notices" data-testid="evidence-cut">
      <b>Some lists here are long, so this record lists only their first entries.</b>
      <ul className="ev-list">
        {lists.map(([path, all]) => (
          <li key={path}>
            {listName(path)}: {firstOf(shownOf(path), all)}
          </li>
        ))}
      </ul>
    </div>
  );
}

/** Said under a list the record cut. */
export function CutNote({
  cut,
  path,
  shown,
}: {
  cut: EvidencePack['cut'];
  path: string;
  shown: number;
}): ReactElement | null {
  const all = cut?.[path];
  if (all === undefined) return null;
  // read to its end: what checking it against the signed record found, in place of the count
  if (all <= shown) {
    return <CheckedLine path={path} all={all} name={listName(path)} />;
  }
  return (
    <p className="ev-p small muted row">
      <span data-testid={`evidence-cut-${path}`}>
        This record lists {firstOf(shown, all)} {listName(path)}.
      </span>
      <MoreButton path={path} shown={shown} all={all} />
    </p>
  );
}

/** Beside an entry whose values were cut short (each ends in “…”). */
export function CutMark({ clipped }: { clipped?: true }): ReactElement | null {
  if (!clipped) return null;
  return (
    <div className="tiny muted" data-testid="evidence-cut-short">
      <Scissors size={10} aria-hidden /> Values cut short (“…”): too long to show whole here.
    </div>
  );
}
