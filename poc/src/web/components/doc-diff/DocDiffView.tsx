/**
 * The document diff: the redline (inserted and deleted words in place, or the
 * two versions side by side), the list of changed paragraphs with
 * Previous/Next, and the inspector for the selected paragraph.
 */
import { useEffect, useRef, useState, type ReactElement } from 'react';
import {
  ArrowDownToLine,
  ArrowUpFromLine,
  ChevronLeft,
  ChevronRight,
  MessageSquareText,
} from 'lucide-react';
import type { BlockDiff, DocBlock, DocDiff, DocModel } from '../../../engine/browser';
import type { CommentThread } from '../../../shared/api-types';
import { KindChips } from '../Kinds';
import { scrollWithin } from '../SheetGrid';
import {
  blockClass,
  blockKey,
  blockTestId,
  changeSwatch,
  changeTitle,
  changedWords,
  isMoveOrigin,
  navPosText,
  pageItems,
  sectionName,
  sideClass,
  stepIndex,
  threadsByBlock,
} from './items';
import { ParagraphInspector } from './ParagraphInspector';
import { BlockShell, ClickableBlock, RunsText, Segs, type Side } from './text';

interface Props {
  diff: DocDiff;
  before: DocModel;
  after: DocModel;
  threads?: CommentThread[];
  crId?: number;
  canComment?: boolean;
  onThreadsChanged?: () => void;
  /** paragraph (new-version index) to select on arrival */
  initialBlock?: number | null;
}

export function DocDiffView({
  diff,
  before,
  after,
  threads = [],
  crId,
  canComment,
  onThreadsChanged,
  initialBlock,
}: Props): ReactElement {
  const [mode, setMode] = useState<'inline' | 'sbs'>('inline');
  const [onlyChanges, setOnlyChanges] = useState(false);
  const [expanded, setExpanded] = useState<ReadonlySet<number>>(new Set());
  /** index into diff.blocks */
  const [selected, setSelected] = useState<number | null>(null);
  /** a new object each time a paragraph should be scrolled into view */
  const [scrollRequest, setScrollRequest] = useState<{ index: number } | null>(null);
  const scroller = useRef<HTMLDivElement>(null);
  const threadMap = threadsByBlock(threads);
  const threadsOn = (block: BlockDiff): CommentThread[] =>
    block.newIndex === null ? [] : (threadMap.get(block.newIndex) ?? []);

  const select = (index: number): void => {
    setSelected(index);
    setScrollRequest({ index });
  };

  // scroll once the selection has rendered (a folded paragraph may only now be on the page)
  useEffect(() => {
    const container = scroller.current;
    if (!scrollRequest || !container) return;
    const el = container.querySelector<HTMLElement>(`[data-bi="${scrollRequest.index}"]`);
    if (el) scrollWithin(container, el);
  }, [scrollRequest]);

  // select the requested paragraph on arrival, and again whenever a different one is requested
  const [appliedInitial, setAppliedInitial] = useState<number | null | undefined>(undefined);
  if (initialBlock !== appliedInitial) {
    setAppliedInitial(initialBlock);
    const index =
      initialBlock === null || initialBlock === undefined
        ? -1
        : diff.blocks.findIndex((b) => b.newIndex === initialBlock);
    if (index >= 0) select(index);
  }

  // a moved paragraph is one change: list its new position, not the marker left where it was
  const changed = diff.blocks
    .map((block, index) => ({ block, index }))
    .filter(({ block }) => block.status !== 'same' && !isMoveOrigin(block));
  const position = selected === null ? -1 : changed.findIndex((c) => c.index === selected);
  const step = (direction: 1 | -1): void => {
    if (!changed.length) return;
    select(changed[stepIndex(position, direction, changed.length)].index);
  };
  const selectedBlock = selected === null ? null : diff.blocks[selected];
  const items = pageItems(diff.blocks, onlyChanges, expanded, (b) => threadsOn(b).length > 0);

  return (
    <div className="col" style={{ gap: 10 }}>
      <div className="row" style={{ flexWrap: 'wrap' }}>
        <Legend />
        <KindChips kind="docx" counts={diff.counts} compact testId="doc-kinds" />
        <span className="grow" />
        <div className="row nav-box" style={{ gap: 4 }}>
          <button
            type="button"
            className="btn sm"
            onClick={() => step(-1)}
            disabled={!changed.length}
            data-testid="doc-nav-prev"
          >
            <ChevronLeft size={14} /> Previous
          </button>
          <span className="small muted nav-pos" data-testid="doc-nav-pos">
            {navPosText(position, changed.length)}
          </span>
          <button
            type="button"
            className="btn sm"
            onClick={() => step(1)}
            disabled={!changed.length}
            data-testid="doc-nav-next"
          >
            Next <ChevronRight size={14} />
          </button>
        </div>
        <label className="toggle">
          <input
            type="checkbox"
            checked={onlyChanges}
            onChange={(e) => setOnlyChanges(e.target.checked)}
          />{' '}
          Only show changed paragraphs
        </label>
        <div className="seg">
          <button
            type="button"
            className={mode === 'inline' ? 'on' : ''}
            onClick={() => setMode('inline')}
            data-testid="mode-inline"
          >
            Redline
          </button>
          <button
            type="button"
            className={mode === 'sbs' ? 'on' : ''}
            onClick={() => setMode('sbs')}
            data-testid="mode-sbs"
          >
            Side by side
          </button>
        </div>
      </div>
      <div className="doc-layout">
        <div className="pane">
          <div className="doc-scroll" ref={scroller}>
            <div className={`doc-page ${mode === 'sbs' ? 'sbs' : ''}`} data-testid="doc-page">
              {mode === 'sbs' ? (
                <div className="sbs-grid">
                  <div className="sbs-head">Before (starting point)</div>
                  <div className="sbs-head">After (this draft)</div>
                </div>
              ) : null}
              {items.map((item) => {
                if (item.kind === 'gap') {
                  return (
                    <button
                      type="button"
                      key={`gap-${item.from}`}
                      className="collapsed-run"
                      onClick={() => setExpanded((open) => new Set(open).add(item.from))}
                    >
                      {item.to - item.from + 1} unchanged paragraphs, click to show
                    </button>
                  );
                }
                const block = diff.blocks[item.index];
                return (
                  <PageBlock
                    key={blockKey(block)}
                    diff={diff}
                    block={block}
                    index={item.index}
                    before={before}
                    after={after}
                    mode={mode}
                    selected={selected === item.index}
                    threadCount={threadsOn(block).length}
                    onSelect={setSelected}
                  />
                );
              })}
            </div>
          </div>
        </div>
        <div className="pane">
          <div className="pane-h">
            {selectedBlock ? 'Paragraph details' : 'Changes'}{' '}
            {selectedBlock ? (
              <button
                type="button"
                className="btn ghost sm"
                style={{ marginLeft: 'auto' }}
                onClick={() => setSelected(null)}
              >
                All changes
              </button>
            ) : null}
          </div>
          <div className="pane-b">
            {selectedBlock ? (
              <ParagraphInspector
                diff={diff}
                block={selectedBlock}
                after={after}
                threads={threadsOn(selectedBlock)}
                crId={crId}
                canComment={canComment}
                onThreadsChanged={onThreadsChanged}
              />
            ) : (
              <div>
                <div className="inspector" style={{ paddingBottom: 6 }}>
                  <div className="small muted">
                    {diff.summary}.{' '}
                    {crId === undefined
                      ? 'Click a change to jump to it.'
                      : 'Click a paragraph to comment on it.'}
                  </div>
                </div>
                {changed.map(({ block, index }) => (
                  <ChangeRow
                    key={blockKey(block)}
                    diff={diff}
                    block={block}
                    onSelect={() => select(index)}
                  />
                ))}
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}

function Legend(): ReactElement {
  return (
    <div className="legend">
      <span>
        <ins className="w">inserted words</ins>
      </span>
      <span>
        <del className="w">deleted words</del>
      </span>
      <span>
        <i className="swatch ins" /> new paragraph
      </span>
      <span>
        <i className="swatch del" /> removed paragraph
      </span>
      <span>
        <i className="swatch move" /> moved paragraph
      </span>
    </div>
  );
}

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
        {edited ? <Segs segs={block.segments} show={side} /> : after?.text}
      </>
    );
  }
  if (block.status === 'inserted')
    return showsAfter ? <ins className="w">{after?.text}</ins> : null;
  if (block.status === 'deleted') return showsBefore ? <>{before?.text}</> : null;
  return <Segs segs={block.segments} show={side} />;
}

/** One paragraph of the diff on the page, as a redline or as two columns. */
function PageBlock({
  diff,
  block,
  index,
  before,
  after,
  mode,
  selected,
  threadCount,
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
  onSelect: (index: number) => void;
}): ReactElement {
  const blockBefore = block.oldIndex === null ? undefined : before.blocks[block.oldIndex];
  const blockAfter = block.newIndex === null ? undefined : after.blocks[block.newIndex];
  const shell = blockAfter ?? blockBefore;
  const selectedClass = selected ? 'sel' : '';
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
      <ThreadMark count={threadCount} />
    </ClickableBlock>
  );
}

function ChangeRow({
  diff,
  block,
  onSelect,
}: {
  diff: DocDiff;
  block: BlockDiff;
  onSelect: () => void;
}): ReactElement {
  const moveFrom = block.move?.from;
  return (
    <button type="button" className="chg" onClick={onSelect} data-testid="doc-change-item">
      <i className={`swatch ${changeSwatch(block)} sw`} />
      <div className="grow" style={{ minWidth: 0 }}>
        <div className="bold">{changeTitle(block)}</div>
        {moveFrom === undefined ? null : (
          <div className="muted tiny">from {sectionName(diff.blocks[moveFrom])}</div>
        )}
        <div className="muted tiny">{block.section ?? 'Preamble'}</div>
        <div className="vals ellipsis">{changedWords(block)}</div>
      </div>
    </button>
  );
}
