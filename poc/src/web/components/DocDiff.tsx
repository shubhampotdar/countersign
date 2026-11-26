import { Fragment, useEffect, useRef, useState, type ReactNode } from 'react';
import { MessageSquare, MessageSquareText } from 'lucide-react';
import type { DocBlock, DocModel } from '../../engine/docx/parse';
import type { BlockDiff, DocDiff, Segment } from '../../engine/docx/diff';
import { NewComment, ThreadCard, type Thread } from './Comments';
import { scrollWithin } from './SheetGrid';

function BlockShell({ block, children }: { block: DocBlock | undefined; children: ReactNode }) {
  if (!block) return <p>{children}</p>;
  if (block.level === 0) return <h1 className="doc-title">{children}</h1>;
  if (block.level !== undefined) return <h2 className="doc-h">{children}</h2>;
  if (block.align === 'center') return <p className="centered">{children}</p>;
  if (block.kind === 'table') return <p style={{ whiteSpace: 'pre-wrap', fontFamily: 'var(--mono)', fontSize: 12 }}>{children}</p>;
  return <p>{children}</p>;
}

export function Segs({ segs, show = 'both' }: { segs: Segment[]; show?: 'both' | 'before' | 'after' }) {
  return (
    <>
      {segs.map((s, i) => {
        if (s.op === 'eq') return <Fragment key={i}>{s.text}</Fragment>;
        if (s.op === 'ins') return show === 'before' ? null : <ins key={i} className="w">{s.text}</ins>;
        return show === 'after' ? null : <del key={i} className="w">{s.text}</del>;
      })}
    </>
  );
}

export function RunsText({ block }: { block: DocBlock }) {
  if (!block.runs?.length) return <>{block.text}</>;
  return <>{block.runs.map((r, i) => <span key={i} style={{ fontWeight: r.b ? 700 : undefined, fontStyle: r.i ? 'italic' : undefined, textDecoration: r.u ? 'underline' : undefined }}>{r.text}</span>)}</>;
}

interface Props {
  diff: DocDiff;
  before: DocModel;
  after: DocModel;
  threads?: Thread[];
  crId?: number;
  canComment?: boolean;
  onThreadsChanged?: () => void;
  initialBlock?: number | null;
}

export function DocDiffView({ diff, before, after, threads = [], crId, canComment, onThreadsChanged, initialBlock }: Props) {
  const [mode, setMode] = useState<'inline' | 'sbs'>('inline');
  const [onlyChanges, setOnlyChanges] = useState(false);
  const [expanded, setExpanded] = useState<Record<number, boolean>>({});
  const [sel, setSel] = useState<number | null>(null); // index into diff.blocks
  const scroller = useRef<HTMLDivElement>(null);
  const threadByBlock = new Map<number, Thread[]>();
  for (const t of threads) {
    if (t.anchor?.block === undefined || t.outdated) continue;
    threadByBlock.set(t.anchor.block, [...(threadByBlock.get(t.anchor.block) ?? []), t]);
  }

  const select = (i: number) => {
    setSel(i);
    setTimeout(() => {
      const el = scroller.current?.querySelector<HTMLElement>(`[data-bi="${i}"]`);
      if (el && scroller.current) scrollWithin(scroller.current, el);
    }, 30);
  };
  useEffect(() => {
    if (initialBlock === null || initialBlock === undefined) return;
    const i = diff.blocks.findIndex((b) => b.newIndex === initialBlock);
    if (i >= 0) select(i);
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [initialBlock]);

  const changed = diff.blocks.map((b, i) => ({ b, i })).filter(({ b }) => b.status !== 'same');
  const selBlock = sel !== null ? diff.blocks[sel] : null;

  // group consecutive unchanged blocks for "only changes" mode
  const items: Array<{ kind: 'block'; i: number } | { kind: 'gap'; from: number; to: number }> = [];
  for (let i = 0; i < diff.blocks.length; i++) {
    if (onlyChanges && diff.blocks[i].status === 'same' && !threadByBlock.has(diff.blocks[i].newIndex!)) {
      let j = i;
      while (j + 1 < diff.blocks.length && diff.blocks[j + 1].status === 'same' && !threadByBlock.has(diff.blocks[j + 1].newIndex!)) j++;
      if (j - i >= 1 && !expanded[i]) { items.push({ kind: 'gap', from: i, to: j }); i = j; continue; }
    }
    items.push({ kind: 'block', i });
  }

  const render = (b: BlockDiff, i: number) => {
    const blkBefore = b.oldIndex !== null ? before.blocks[b.oldIndex] : undefined;
    const blkAfter = b.newIndex !== null ? after.blocks[b.newIndex] : undefined;
    const cls = b.status === 'inserted' ? 'b-ins' : b.status === 'deleted' ? 'b-del' : b.status === 'modified' ? 'b-mod' : '';
    const nThreads = b.newIndex !== null ? threadByBlock.get(b.newIndex)?.length ?? 0 : 0;
    const shell = blkAfter ?? blkBefore;
    const content = (side: 'both' | 'before' | 'after') => {
      if (b.status === 'same') return blkAfter ? <RunsText block={blkAfter} /> : null;
      if (b.status === 'inserted') return side === 'before' ? null : <ins className="w">{blkAfter?.text}</ins>;
      if (b.status === 'deleted') return side === 'after' ? null : <>{blkBefore?.text}</>;
      return <Segs segs={b.segments} show={side} />;
    };
    if (mode === 'sbs') {
      return (
        <div key={i} className="sbs-grid">
          <div data-bi={i} className={`blk ${b.status === 'deleted' ? 'b-del' : b.status === 'modified' ? 'b-mod' : ''} ${sel === i ? 'sel' : ''}`} onClick={() => setSel(i)} style={b.status === 'inserted' ? { visibility: 'hidden' } : undefined}>
            <BlockShell block={blkBefore ?? shell}>{content('before')}</BlockShell>
          </div>
          <div className={`blk ${b.status === 'inserted' ? 'b-ins' : b.status === 'modified' ? 'b-mod' : ''} ${sel === i ? 'sel' : ''}`} onClick={() => setSel(i)} style={b.status === 'deleted' ? { visibility: 'hidden' } : undefined}>
            <BlockShell block={blkAfter ?? shell}>{content('after')}</BlockShell>
            {nThreads > 0 && <span className="bmark" title={`${nThreads} comment thread(s)`}><MessageSquareText size={14} /></span>}
          </div>
        </div>
      );
    }
    return (
      <div key={i} data-bi={i} className={`blk ${cls} ${sel === i ? 'sel' : ''}`} onClick={() => setSel(i)} data-testid={`blk-${b.status}`}>
        <BlockShell block={shell}>{content('both')}</BlockShell>
        {nThreads > 0 && <span className="bmark" title={`${nThreads} comment thread(s)`}><MessageSquareText size={14} /></span>}
      </div>
    );
  };

  return (
    <div className="col" style={{ gap: 10 }}>
      <div className="row" style={{ flexWrap: 'wrap' }}>
        <div className="legend">
          <span><ins className="w">inserted words</ins></span>
          <span><del className="w">deleted words</del></span>
          <span><i className="swatch ins" /> new paragraph</span>
          <span><i className="swatch del" /> removed paragraph</span>
        </div>
        <span className="grow" />
        <label className="toggle"><input type="checkbox" checked={onlyChanges} onChange={(e) => setOnlyChanges(e.target.checked)} /> Only show changed paragraphs</label>
        <div className="seg">
          <button className={mode === 'inline' ? 'on' : ''} onClick={() => setMode('inline')} data-testid="mode-inline">Redline</button>
          <button className={mode === 'sbs' ? 'on' : ''} onClick={() => setMode('sbs')} data-testid="mode-sbs">Side by side</button>
        </div>
      </div>
      <div className="doc-layout">
        <div className="pane">
          <div className="doc-scroll" ref={scroller}>
            <div className={`doc-page ${mode === 'sbs' ? 'sbs' : ''}`} data-testid="doc-page">
              {mode === 'sbs' && <div className="sbs-grid"><div className="sbs-head">Before (starting point)</div><div className="sbs-head">After (this draft)</div></div>}
              {items.map((it) => it.kind === 'gap'
                ? <div key={`g${it.from}`} className="collapsed-run" onClick={() => setExpanded((e) => ({ ...e, [it.from]: true }))}>{it.to - it.from + 1} unchanged paragraphs, click to show</div>
                : render(diff.blocks[it.i], it.i))}
            </div>
          </div>
        </div>
        <div className="pane">
          <div className="pane-h">{selBlock ? 'Paragraph details' : 'Changes'} {selBlock && <button className="btn ghost sm" style={{ marginLeft: 'auto' }} onClick={() => setSel(null)}>All changes</button>}</div>
          <div className="pane-b">
            {!selBlock && (
              <div>
                <div className="inspector" style={{ paddingBottom: 6 }}><div className="small muted">{diff.summary}. {crId !== undefined ? 'Click a paragraph to comment on it.' : 'Click a change to jump to it.'}</div></div>
                {changed.map(({ b, i }) => (
                  <div key={i} className="chg" onClick={() => select(i)} data-testid="doc-change-item">
                    <i className={`swatch ${b.status === 'inserted' ? 'ins' : b.status === 'deleted' ? 'del' : 'input'} sw`} />
                    <div className="grow" style={{ minWidth: 0 }}>
                      <div className="bold">{b.status === 'inserted' ? 'Paragraph added' : b.status === 'deleted' ? 'Paragraph removed' : 'Wording changed'}</div>
                      <div className="muted tiny">{b.section ?? 'Preamble'}</div>
                      <div className="vals ellipsis">{b.segments.filter((s) => s.op !== 'eq').map((s) => s.text.trim()).join(' … ').slice(0, 90)}</div>
                    </div>
                  </div>
                ))}
              </div>
            )}
            {selBlock && (
              <div className="inspector" data-testid="doc-inspector">
                <div className="row">
                  <div className="grow bold">{selBlock.newIndex !== null ? `Paragraph ${selBlock.newIndex + 1}` : `Removed paragraph (was ${selBlock.oldIndex! + 1})`}</div>
                  <span className={`type-badge ${selBlock.status === 'inserted' ? 'ins' : selBlock.status === 'deleted' ? 'del' : selBlock.status === 'modified' ? 'input' : 'none'}`}>
                    {selBlock.status === 'same' ? 'Unchanged' : selBlock.status === 'modified' ? 'Wording changed' : selBlock.status === 'inserted' ? 'Added' : 'Removed'}
                  </span>
                </div>
                {selBlock.section && <div className="small muted">Section: {selBlock.section}</div>}
                {selBlock.status === 'modified' && (
                  <>
                    <div className="valbox before"><div className="tiny muted bold">BEFORE</div><div style={{ fontFamily: 'Georgia, serif' }}><Segs segs={selBlock.segments} show="before" /></div></div>
                    <div className="valbox after"><div className="tiny muted bold">AFTER</div><div style={{ fontFamily: 'Georgia, serif' }}><Segs segs={selBlock.segments} show="after" /></div></div>
                  </>
                )}
                {crId !== undefined && selBlock.newIndex !== null && (
                  <div className="col" style={{ gap: 10 }}>
                    <div className="row small bold"><MessageSquare size={14} /> Comments on this paragraph</div>
                    {(threadByBlock.get(selBlock.newIndex) ?? []).map((t) => <ThreadCard key={t.id} t={t} compact onChanged={() => onThreadsChanged?.()} canWrite={canComment} />)}
                    {canComment && (
                      <NewComment crId={crId} anchor={{ block: selBlock.newIndex, excerpt: after.blocks[selBlock.newIndex]?.text.slice(0, 80) }} onPosted={() => onThreadsChanged?.()} placeholder="Comment on this paragraph…" />
                    )}
                  </div>
                )}
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}

/** Read-only rendering of a document version. */
export function DocView({ model, onSelect, selected, edited }: { model: DocModel; onSelect?: (i: number) => void; selected?: number | null; edited?: Map<number, string> }) {
  return (
    <div className="doc-scroll" style={{ height: '100%' }}>
      <div className="doc-page">
        {model.blocks.map((b, i) => (
          <div key={i} className={`blk ${selected === i ? 'sel' : ''} ${edited?.has(i) ? 'b-mod' : ''}`} onClick={() => onSelect?.(i)}>
            <BlockShell block={b}>{edited?.has(i) ? edited.get(i) : <RunsText block={b} />}</BlockShell>
          </div>
        ))}
      </div>
    </div>
  );
}
