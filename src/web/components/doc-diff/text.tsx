/**
 * How a paragraph is drawn: its heading or paragraph element, its formatted
 * runs, its word changes in place, and the clickable wrapper the diff and the
 * read-only view put around it.
 */
import { type CSSProperties, type KeyboardEvent, type ReactElement, type ReactNode } from 'react';
import type { DocBlock, Segment } from '../../../engine/browser';
import { heldModifier } from '../../keyboard';

export function BlockShell({
  block,
  children,
}: {
  block: DocBlock | undefined;
  children: ReactNode;
}): ReactElement {
  if (!block) return <p>{children}</p>;
  if (block.level === 0) return <h1 className="doc-title">{children}</h1>;
  if (block.level !== undefined) return <h2 className="doc-h">{children}</h2>;
  if (block.align === 'center') return <p className="centered">{children}</p>;
  if (block.kind === 'table') {
    return (
      <p style={{ whiteSpace: 'pre-wrap', fontFamily: 'var(--mono)', fontSize: 12 }}>{children}</p>
    );
  }
  return <p>{children}</p>;
}

export type Side = 'both' | 'before' | 'after';

function SegmentText({ segment, show }: { segment: Segment; show: Side }): ReactElement | null {
  if (segment.op === 'eq') return <>{segment.text}</>;
  if (segment.op === 'ins')
    return show === 'before' ? null : <ins className="w">{segment.text}</ins>;
  return show === 'after' ? null : <del className="w">{segment.text}</del>;
}

/** Word changes in place: inserted words underlined, deleted ones struck through (or one side only). */
export function Segs({ segs, show = 'both' }: { segs: Segment[]; show?: Side }): ReactElement {
  return (
    <>
      {segs.map((segment, position) => (
        // oxlint-disable-next-line react/no-array-index-key -- word segments have no identity and never reorder
        <SegmentText key={position} segment={segment} show={show} />
      ))}
    </>
  );
}

/** A paragraph's text with its bold, italic and underlined runs. */
export function RunsText({ block }: { block: DocBlock }): ReactElement {
  if (!block.runs?.length) return <>{block.text}</>;
  return (
    <>
      {block.runs.map((run, position) => (
        <span
          // oxlint-disable-next-line react/no-array-index-key -- runs are fixed pieces of one paragraph, in reading order
          key={position}
          style={{
            fontWeight: run.b ? 700 : undefined,
            fontStyle: run.i ? 'italic' : undefined,
            textDecoration: run.u ? 'underline' : undefined,
          }}
        >
          {run.text}
        </span>
      ))}
    </>
  );
}

/**
 * A paragraph on the page that selects it when clicked. It stays a <div>
 * with a button role because it holds the paragraph's own heading or <p>,
 * which a <button> may not contain.
 */
export function ClickableBlock({
  className,
  style,
  onActivate,
  children,
  ...data
}: {
  className: string;
  style?: CSSProperties;
  onActivate: () => void;
  children: ReactNode;
  'data-bi'?: number;
  'data-testid'?: string;
}): ReactElement {
  const onKeyDown = (e: KeyboardEvent): void => {
    if ((e.key === 'Enter' || e.key === ' ') && !heldModifier(e)) {
      e.preventDefault();
      onActivate();
    }
  };
  return (
    <div
      // oxlint-disable-next-line jsx-a11y/prefer-tag-over-role -- holds headings and paragraphs, which a <button> may not contain
      role="button"
      tabIndex={0}
      className={className}
      style={style}
      onClick={onActivate}
      onKeyDown={onKeyDown}
      {...data}
    >
      {children}
    </div>
  );
}
