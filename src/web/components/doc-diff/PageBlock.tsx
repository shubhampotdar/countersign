/** A paragraph of the document diff on the page: its text, word changes or move marker, either side. */
import type { ReactElement } from 'react';
import { ArrowDownToLine, ArrowUpFromLine, MessageSquareText } from 'lucide-react';
import type { BlockDiff, DocBlock, DocDiff, DocModel } from '../../../engine/browser';
import { DECISION_MARK_WORDS, type DecisionMark } from '../sheet-grid/GridCell';
import { blockClass, blockTestId, sectionName, sideClass } from './items';
import { BlockShell, ClickableBlock, RunsText, Segs, type Side } from './text';

function ThreadMark({ count }: { count: number }): ReactElement | null {
  if (count <= 0) return null;
  return (
    <span className="bmark" title={`${count} comment thread(s)`}>
      <MessageSquareText size={14} />
    </span>
  );
}

/** What a paragraph shows on one side: its text, its word changes, or a move marker. */
function BlockContent({
  diff,
  block,
  before,
  after,
  side,
}: {
  diff: DocDiff;
  block: BlockDiff;
  before: DocBlock | undefined;
  after: DocBlock | undefined;
  side: Side;
}): ReactElement | null {
  const showsBefore = side !== 'after';
  const showsAfter = side !== 'before';
  if (block.status === 'same') return after ? <RunsText block={after} /> : null;
  const moveTo = block.move?.to;
  const moveFrom = block.move?.from;
  if (moveTo !== undefined) {
    if (!showsBefore) return null;
    return (
      <>
        <span className="move-tag" data-testid="moved-away">
          <ArrowDownToLine size={11} /> Moved to {sectionName(diff.blocks[moveTo])}
        </span>{' '}
        <span className="moved-away-text">{before?.text}</span>
      </>
    );
  }
  if (moveFrom !== undefined) {
    if (!showsAfter) return null;
    const edited = block.move?.edited ?? false;
    return (
      <>
        <span className="move-tag" data-testid="moved-here">
          <ArrowUpFromLine size={11} /> Moved from {sectionName(diff.blocks[moveFrom])}
          {edited ? ', and edited' : ''}
        </span>{' '}
        {edited ? (
          <Segs segs={block.segments} show={side} before={before} after={after} />
        ) : after ? (
          <RunsText block={after} />
        ) : null}
      </>
    );
  }
  if (block.status === 'inserted')
    return showsAfter && after ? <RunsText block={after} as="ins" /> : null;
  if (block.status === 'deleted') return showsBefore && before ? <RunsText block={before} /> : null;
  return <Segs segs={block.segments} show={side} before={before} after={after} />;
}

/** One paragraph of the diff on the page, as a redline or as two columns. */
export function PageBlock({
  diff,
  block,
  index,
  before,
  after,
  mode,
  selected,
  threadCount,
  decision,
  onSelect,
}: {
  diff: DocDiff;
  block: BlockDiff;
  index: number;
  before: DocModel;
  after: DocModel;
  mode: 'inline' | 'sbs';
  selected: boolean;
  threadCount: number;
  /** a conflict's place, decided or not (the merged file's preview) */
  decision?: DecisionMark;
  onSelect: (index: number) => void;
}): ReactElement {
  const blockBefore = block.oldIndex === null ? undefined : before.blocks[block.oldIndex];
  const blockAfter = block.newIndex === null ? undefined : after.blocks[block.newIndex];
  const shell = blockAfter ?? blockBefore;
  const selectedClass = `${selected ? 'sel' : ''}${decision ? ` ${decision}` : ''}`;
  const decidedWords = decision ? (
    <span className="sr-only">{DECISION_MARK_WORDS[decision]}</span>
  ) : null;
  const content = (side: Side): ReactElement => (
    <BlockContent diff={diff} block={block} before={blockBefore} after={blockAfter} side={side} />
  );
  if (mode === 'sbs') {
    return (
      <div className="sbs-grid">
        <ClickableBlock
          data-bi={index}
          className={`blk ${sideClass(block, 'before')} ${selectedClass}`}
          onActivate={() => onSelect(index)}
          style={block.status === 'inserted' ? { visibility: 'hidden' } : undefined}
        >
          <BlockShell block={blockBefore ?? shell}>{content('before')}</BlockShell>
        </ClickableBlock>
        <ClickableBlock
          className={`blk ${sideClass(block, 'after')} ${selectedClass}`}
          onActivate={() => onSelect(index)}
          style={block.status === 'deleted' ? { visibility: 'hidden' } : undefined}
        >
          <BlockShell block={blockAfter ?? shell}>{content('after')}</BlockShell>
          {decidedWords}
          <ThreadMark count={threadCount} />
        </ClickableBlock>
      </div>
    );
  }
  // clicking where a paragraph used to be selects it where it went
  const target = block.move?.to ?? index;
  return (
    <ClickableBlock
      data-bi={index}
      className={`blk ${blockClass(block)} ${selectedClass}`}
      onActivate={() => onSelect(target)}
      data-testid={blockTestId(block)}
    >
      <BlockShell block={shell}>{content('both')}</BlockShell>
      {decidedWords}
      <ThreadMark count={threadCount} />
    </ClickableBlock>
  );
}
