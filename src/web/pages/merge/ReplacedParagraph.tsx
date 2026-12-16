/**
 * A paragraph one side rewrote and the other edited. Where the engine reads the rewrite as the
 * paragraph deleted and new ones put in its place, a card saying only "deleted" hides the new
 * wording, and keeping the edit keeps both. So the deleting side shows what replaced it
 * (`replacedWith`, the paragraphs it put in that place), and each option shows the paragraphs it
 * writes there (`lines`).
 *
 * `replacedWith` is read as given, not from the engine's type: it is the field proposed to the
 * engine track for this (round seventeen), and a conflict without it shows as before.
 */
import type { ReactElement } from 'react';
import type { MergeConflict } from '../../../shared/api/engine';

type ConflictVersion = NonNullable<MergeConflict['main']>;

/** The paragraphs a deleting side put in the deleted one's place; none when it put none. */
export function replacedWithOf(version: ConflictVersion | undefined): string[] {
  if (!version || version.exists || !('replacedWith' in version)) return [];
  const { replacedWith } = version;
  return Array.isArray(replacedWith)
    ? replacedWith.filter((text): text is string => typeof text === 'string')
    : [];
}

/** The deleting side, shown as what replaced the paragraph. */
export function ReplacedWith({ texts }: { texts: string[] }): ReactElement {
  return (
    <span className="t">
      <span className="small muted">Replaced this paragraph with:</span>
      {texts.map((text, i) => (
        // the same wording can come twice: its place is its key
        // oxlint-disable-next-line react/no-array-index-key -- paragraphs in order, never reordered
        <ins key={i} className="block">
          {text}
        </ins>
      ))}
    </span>
  );
}

/** Under a deleted-and-edited paragraph's options: what each writes in that place. */
export function OptionLines({ conflict }: { conflict: MergeConflict }): ReactElement | null {
  const shown = conflict.options.filter((option) => option.lines !== undefined);
  if (shown.length === 0) return null;
  return (
    <dl className="option-lines small">
      {shown.map((option) => (
        <div key={option.key} data-testid={`option-lines-${option.key}`}>
          <dt className="muted">“{option.label}” writes here:</dt>
          {option.lines?.length ? (
            option.lines.map((line, i) => (
              // oxlint-disable-next-line react/no-array-index-key -- paragraphs in order, never reordered
              <dd key={i}>{line}</dd>
            ))
          ) : (
            <dd className="muted">Nothing: the paragraph goes.</dd>
          )}
        </div>
      ))}
    </dl>
  );
}
