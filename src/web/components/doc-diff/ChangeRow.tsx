/** One changed paragraph in the document diff's list of changes. */
import type { ReactElement } from 'react';
import type { BlockDiff, DocDiff } from '../../../engine/browser';
import { changeSwatch, changedWords, changeTitle, sectionName } from './items';

export function ChangeRow({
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
