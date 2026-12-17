/**
 * The document diff: the redline (inserted and deleted words in place, or the
 * two versions side by side), the list of changed paragraphs with
 * Previous/Next, and the inspector for the selected paragraph.
 */
import { useEffect, useMemo, useRef, useState, type ReactElement } from 'react';
import type { BlockDiff, DocModel } from '../../../engine/browser';
import type { DocDiff } from '../../../shared/api/engine';
import type { CommentThread } from '../../../shared/api/change-requests';
import { Notices } from '../Notices';
import { AlsoDifferent, listsMore } from '../item-changes/AlsoDifferent';
import { ItemSections } from '../item-changes/ItemSections';
import { docItemSections, type ItemChange } from '../item-changes/item-kinds';
import { OtherChanges } from '../other-changes/OtherChanges';
import { KNOWN_DIFF_PARTS, otherChanges } from '../other-changes/other-changes';
import { scrollWithin } from '../sheet-grid/scroll';
import { ChangeRow } from './ChangeRow';
import { DocToolbar, type DocMode } from './DocToolbar';
import { blockKey, isMoveOrigin, pageItems, stepIndex, threadsByBlock } from './items';
import { PageBlock } from './PageBlock';
import { ParagraphInspector } from './ParagraphInspector';
import type { DecisionMark } from '../sheet-grid/GridCell';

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
  /** a paragraph (new-version index) to select and scroll to: a new object each time, the same one again included */
  reveal?: { block: number } | null;
  /** paragraphs (by index in the later document) of a conflict, decided or not: the merged file's preview */
  decisionMarks?: ReadonlyMap<number, DecisionMark>;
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
  reveal = null,
  decisionMarks,
}: Props): ReactElement {
  const [mode, setMode] = useState<DocMode>('inline');
  const [onlyChanges, setOnlyChanges] = useState(false);
  const [expanded, setExpanded] = useState<ReadonlySet<number>>(new Set());
  /** index into diff.blocks */
  const [selected, setSelected] = useState<number | null>(null);
  /** a new object each time a paragraph should be scrolled into view */
  const [scrollRequest, setScrollRequest] = useState<{ index: number } | null>(null);
  const scroller = useRef<HTMLDivElement>(null);
  const others = useMemo(() => otherChanges(diff, KNOWN_DIFF_PARTS.docx), [diff]);
  const itemSections = useMemo(() => docItemSections(diff), [diff]);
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
  const [appliedReveal, setAppliedReveal] = useState<{ block: number } | null>(null);
  if (reveal !== appliedReveal) {
    setAppliedReveal(reveal);
    const index = reveal ? diff.blocks.findIndex((b) => b.newIndex === reveal.block) : -1;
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
  // a note's paragraph: in the later version, or the earlier one when the note was removed
  const showItem = (item: ItemChange): void => {
    if (!('block' in item) || item.block === undefined) return;
    const index = diff.blocks.findIndex((b) =>
      item.change === 'removed' ? b.oldIndex === item.block : b.newIndex === item.block,
    );
    if (index >= 0) select(index);
  };
  const selectedBlock = selected === null ? null : diff.blocks[selected];
  const items = pageItems(diff.blocks, onlyChanges, expanded, (b) => threadsOn(b).length > 0);

  return (
    <div className="col" style={{ gap: 10 }}>
      <Notices notices={diff.notices} />
      <DocToolbar
        counts={diff.counts}
        position={position}
        stepCount={changed.length}
        listsMore={listsMore(itemSections, others, diff.alsoDifferent)}
        onStep={step}
        onlyChanges={onlyChanges}
        onOnlyChanges={setOnlyChanges}
        mode={mode}
        onMode={setMode}
      />
      <OtherChanges changes={others} />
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
                    decision={
                      block.newIndex === null ? undefined : decisionMarks?.get(block.newIndex)
                    }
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
                before={before}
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
      <ItemSections sections={itemSections} onPlace={showItem} />
      <AlsoDifferent items={diff.alsoDifferent} />
    </div>
  );
}
