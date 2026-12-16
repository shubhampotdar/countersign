/** The details of one changed paragraph: what happened to it, its wording before and after, its comments. */
import type { ReactElement } from 'react';
import { MessageSquare } from 'lucide-react';
import type { BlockDiff, DocBlock, DocDiff, DocModel, Segment } from '../../../engine/browser';
import type { CommentThread } from '../../../shared/api/change-requests';
import { NewComment, ThreadCard } from '../Comments';
import { paragraphTitle, sectionName, typeBadge } from './items';
import { Segs } from './text';

/** How much of a paragraph a comment anchor keeps, to show if the paragraph later disappears. */
const ANCHOR_EXCERPT_CHARS = 80;

function BeforeAfter({
  segments,
  beforeTitle,
  afterTitle,
  before,
  after,
}: {
  segments: Segment[];
  beforeTitle: string;
  afterTitle: string;
  /** the paragraph on each side, for its formatting and, for a table, its rows and cells */
  before: DocBlock | undefined;
  after: DocBlock | undefined;
}): ReactElement {
  return (
    <>
      <div className="valbox before">
        <div className="tiny muted bold">{beforeTitle}</div>
        <div style={{ fontFamily: 'Georgia, serif' }}>
          <Segs segs={segments} show="before" before={before} after={after} />
        </div>
      </div>
      <div className="valbox after">
        <div className="tiny muted bold">{afterTitle}</div>
        <div style={{ fontFamily: 'Georgia, serif' }}>
          <Segs segs={segments} show="after" before={before} after={after} />
        </div>
      </div>
    </>
  );
}

export function ParagraphInspector({
  diff,
  block,
  before,
  after,
  threads,
  crId,
  canComment,
  onThreadsChanged,
}: {
  diff: DocDiff;
  block: BlockDiff;
  before: DocModel;
  after: DocModel;
  threads: CommentThread[];
  crId?: number;
  canComment?: boolean;
  onThreadsChanged?: () => void;
}): ReactElement {
  const badge = typeBadge(block);
  const moveFrom = block.move?.from;
  const movedAndEdited = moveFrom !== undefined && Boolean(block.move?.edited);
  const refresh = (): void => onThreadsChanged?.();
  // a moved paragraph's old wording is the deleted half's
  const oldIndex = moveFrom === undefined ? block.oldIndex : diff.blocks[moveFrom]?.oldIndex;
  const sides = {
    before: oldIndex === null || oldIndex === undefined ? undefined : before.blocks[oldIndex],
    after: block.newIndex === null ? undefined : after.blocks[block.newIndex],
  };
  return (
    <div className="inspector" data-testid="doc-inspector">
      <div className="row">
        <div className="grow bold">{paragraphTitle(block)}</div>
        <span className={`type-badge ${badge.tone}`}>{badge.label}</span>
      </div>
      {moveFrom === undefined ? null : (
        <div className="small" data-testid="move-detail">
          Moved from {sectionName(diff.blocks[moveFrom])} to {sectionName(block)}
          {block.move?.edited ? '. The wording changed too:' : ', wording unchanged.'}
        </div>
      )}
      {movedAndEdited ? (
        <BeforeAfter
          segments={block.segments}
          beforeTitle="BEFORE (OLD PLACE)"
          afterTitle="AFTER (NEW PLACE)"
          {...sides}
        />
      ) : null}
      {block.section ? <div className="small muted">Section: {block.section}</div> : null}
      {block.status === 'modified' ? (
        <BeforeAfter segments={block.segments} beforeTitle="BEFORE" afterTitle="AFTER" {...sides} />
      ) : null}
      {crId !== undefined && block.newIndex !== null ? (
        <div className="col" style={{ gap: 10 }}>
          <div className="row small bold">
            <MessageSquare size={14} /> Comments on this paragraph
          </div>
          {threads.map((thread) => (
            <ThreadCard
              key={thread.id}
              t={thread}
              compact
              onChanged={refresh}
              canWrite={canComment}
            />
          ))}
          {canComment ? (
            <NewComment
              crId={crId}
              anchor={{
                block: block.newIndex,
                excerpt: after.blocks[block.newIndex]?.text.slice(0, ANCHOR_EXCERPT_CHARS),
              }}
              onChanged={refresh}
              placeholder="Comment on this paragraph…"
            />
          ) : null}
        </div>
      ) : null}
    </div>
  );
}
