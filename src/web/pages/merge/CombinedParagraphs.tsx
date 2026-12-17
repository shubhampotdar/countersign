/**
 * The paragraphs a document merge combined from both sides' edits to different sentences, every one
 * the preview names, each to be read through before merging: the notice above names only a few.
 * Each can be shown where it is in the merged file's preview, marked there as combined.
 */
import type { ReactElement } from 'react';
import { Layers } from 'lucide-react';
import type { MergePreview } from '../../../shared/api/change-requests';
import { T } from '../../../shared/glossary';
import { shownCount } from '../../format';

/** How much of a paragraph its button quotes. */
const EXCERPT_CHARS = 40;

function excerpt(text: string): string {
  return text.length > EXCERPT_CHARS ? text.slice(0, EXCERPT_CHARS).trimEnd() : text;
}

export function CombinedParagraphs({
  combined,
  count,
  onShow,
}: {
  combined: NonNullable<MergePreview['combined']>;
  /** how many in all, when more than are listed */
  count: number | undefined;
  /** shows one in the merged file's preview; absent for someone who may not ask for it */
  onShow?: (block: number) => void;
}): ReactElement {
  const total = Math.max(count ?? 0, combined.length);
  const more = total - combined.length;
  return (
    <section className="card mb" data-testid="combined-paragraphs" aria-labelledby="combined-title">
      <div className="card-b">
        <h2 className="h3 row" id="combined-title">
          <Layers size={16} aria-hidden />
          {total === 1
            ? `One paragraph holds both ${T.main}’s edit and the draft’s`
            : `${shownCount(total)} paragraphs hold both ${T.main}’s edit and the draft’s`}
        </h2>
        <p className="small muted">
          Each side changed different sentences of {total === 1 ? 'it' : 'them'}, and the merge put
          both in. Read {total === 1 ? 'it' : 'them'} through before merging.
        </p>
        <ol className="combined-list">
          {combined.map((paragraph) => (
            <li key={paragraph.block} className="row">
              <span className="grow">
                {paragraph.text}
                {paragraph.clipped ? '…' : ''}
              </span>
              {onShow ? (
                <button
                  type="button"
                  className="btn sm"
                  // the list holds many of these: each names its paragraph
                  aria-label={`Show it in the merged file: “${excerpt(paragraph.text)}${paragraph.clipped || paragraph.text.length > EXCERPT_CHARS ? '…' : ''}”`}
                  onClick={() => onShow(paragraph.block)}
                >
                  Show it in the merged file
                </button>
              ) : null}
            </li>
          ))}
        </ol>
        {more > 0 ? (
          <p className="small muted">
            and {shownCount(more)} more, marked in the merged file{onShow ? '' : '’s preview'}.
          </p>
        ) : null}
      </div>
    </section>
  );
}
