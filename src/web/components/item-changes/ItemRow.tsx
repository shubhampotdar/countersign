/**
 * One item that changed: which, whether added, removed or changed, a way to its place (a cell in
 * the grid, the paragraph a note hangs on), and before and after with the changed words marked.
 * The same row shows an item's merge conflict, with the choices below it.
 */
import type { ReactElement, ReactNode } from 'react';
import { MapPin } from 'lucide-react';
import { cellReference, type ItemChange } from './item-kinds';
import { withOffsets, wordDiff, type WordPart } from './words';

const CHANGE_WORDS: Record<ItemChange['change'], string> = {
  added: 'Added',
  removed: 'Removed',
  changed: 'Changed',
};

/** Where an item is, in words, when it has a place the view can show. */
export function placeOf(item: ItemChange): string | null {
  if ('address' in item && item.sheet && item.address)
    return cellReference(item.sheet, item.address);
  if ('block' in item && item.block !== undefined) return 'the paragraph';
  return null;
}

function Parts({ parts, mark }: { parts: WordPart[]; mark: 'del' | 'ins' }): ReactElement {
  const Mark = mark;
  return (
    <>
      {withOffsets(parts).map((part) =>
        part.changed ? (
          <Mark key={part.at}>{part.text}</Mark>
        ) : (
          <span key={part.at}>{part.text}</span>
        ),
      )}
    </>
  );
}

function Sides({ before, after }: { before: string | null; after: string | null }): ReactElement {
  const words = before !== null && after !== null ? wordDiff(before, after) : null;
  return (
    <div className="item-sides small mt-sm">
      {before !== null ? (
        <div className="item-side before">
          <span className="item-side-label">Before</span>
          <span className="item-text">
            {words ? <Parts parts={words.before} mark="del" /> : before}
          </span>
        </div>
      ) : null}
      {after !== null ? (
        <div className="item-side after">
          <span className="item-side-label">After</span>
          <span className="item-text">
            {words ? <Parts parts={words.after} mark="ins" /> : after}
          </span>
        </div>
      ) : null}
    </div>
  );
}

export function ItemRow({
  item,
  onPlace,
  children,
}: {
  item: ItemChange;
  /** shows the item's place in the view; absent where there is nothing to show */
  onPlace?: (item: ItemChange) => void;
  /** below the row: a conflict's choices */
  children?: ReactNode;
}): ReactElement {
  const place = placeOf(item);
  return (
    <div className="list-item item-change" data-testid="item-change">
      <span className={`tag item-${item.change}`}>{CHANGE_WORDS[item.change]}</span>
      <div className="grow" style={{ minWidth: 0 }}>
        <div className="row" style={{ gap: 8, flexWrap: 'wrap' }}>
          <b>{item.label}</b>
          {place && onPlace ? (
            <button type="button" className="btn xs ghost" onClick={() => onPlace(item)}>
              <MapPin size={12} aria-hidden /> Show {place}
            </button>
          ) : null}
        </div>
        <Sides before={item.before} after={item.after} />
        {children}
      </div>
    </div>
  );
}

/**
 * An item both sides of a merge changed differently: the starting point, then each side with the
 * words it changed from it marked. The choices go below, as `children`.
 */
export function ItemConflictRow({
  label,
  base,
  main,
  branch,
  mainLabel,
  children,
}: {
  label: string;
  base: string | null;
  main: string | null;
  branch: string | null;
  mainLabel: string;
  children?: ReactNode;
}): ReactElement {
  const against = (text: string | null): ReactNode => {
    // a side that never had it (nor did the starting point) did not remove it
    if (text === null)
      return <span className="muted">{base === null ? '(not there)' : '(removed)'}</span>;
    if (base === null) return text;
    return <Parts parts={wordDiff(base, text).after} mark="ins" />;
  };
  return (
    <div className="item-change" data-testid="item-conflict">
      <b>{label}</b>
      <div className="item-sides small mt-sm">
        <div className="item-side">
          <span className="item-side-label">Was</span>
          <span className="item-text">{base ?? <span className="muted">(not there)</span>}</span>
        </div>
        <div className="item-side">
          <span className="item-side-label">{mainLabel}</span>
          <span className="item-text">{against(main)}</span>
        </div>
        <div className="item-side">
          <span className="item-side-label">Draft</span>
          <span className="item-text">{against(branch)}</span>
        </div>
      </div>
      {children}
    </div>
  );
}
