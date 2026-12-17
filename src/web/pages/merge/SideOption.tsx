/** One side of a conflict (the starting point, Main now, or the draft), which can be picked to keep. */
import type { ReactElement } from 'react';
import { Check } from 'lucide-react';
import type { ConflictVersion, Segment } from '../../../engine/browser';
import { Segs } from '../../components/doc-diff/text';
import { ReplacedWith, replacedWithOf } from './ReplacedParagraph';

function isSegment(value: unknown): value is Segment {
  if (typeof value !== 'object' || value === null) return false;
  const { op, text } = value as Record<string, unknown>;
  return (op === 'eq' || op === 'ins' || op === 'del') && typeof text === 'string';
}

/** A paragraph's word changes, which the server sends as JSON in `detail`. */
function parseSegments(detail: string | undefined): Segment[] | null {
  if (!detail) return null;
  try {
    const parsed: unknown = JSON.parse(detail);
    return Array.isArray(parsed) && parsed.every(isSegment) ? parsed : null;
  } catch {
    return null;
  }
}

export interface Side {
  key: 'base' | 'main' | 'branch';
  who: string;
  version: ConflictVersion | undefined;
}

export function SideOption({
  side,
  isPara,
  selectable,
  chosen,
  onChoose,
  plain = false,
}: {
  side: Side;
  isPara: boolean;
  /** a paragraph's wording as it reads, without its word changes (a rewrite, until asked) */
  plain?: boolean;
  selectable: boolean;
  chosen: boolean;
  onChoose: () => void;
}): ReactElement {
  const { version } = side;
  const segments = plain ? null : parseSegments(version?.detail);
  const replacement = isPara ? replacedWithOf(version) : [];
  return (
    <button
      type="button"
      className={`cf-opt ${selectable ? '' : 'disabled'} ${chosen ? 'chosen' : ''}`}
      // stays focusable when it cannot be picked, so its content can still be read
      aria-disabled={!selectable}
      aria-pressed={selectable ? chosen : undefined}
      onClick={() => {
        if (selectable) onChoose();
      }}
      data-testid={`choose-${side.key}`}
    >
      <span className="who">
        <span>
          {side.who}
          {version?.address && !isPara ? ` · ${version.address}` : ''}
        </span>
        {chosen ? <Check size={14} /> : null}
      </span>
      {replacement.length > 0 ? (
        <ReplacedWith texts={replacement} />
      ) : isPara ? (
        <span className="t">{segments ? <Segs segs={segments} /> : version?.text}</span>
      ) : (
        <>
          <span className="v">{version?.text ?? '—'}</span>
          {version?.formula ? <span className="f">{version.formula}</span> : null}
        </>
      )}
    </button>
  );
}
