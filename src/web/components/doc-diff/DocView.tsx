/** Read-only view of one document version, used by the version preview and the editor. */
import type { ReactElement } from 'react';
import type { DocModel } from '../../../engine/browser';
import { BlockShell, ClickableBlock, RunsText } from './text';

/** Read-only rendering of a document version. */
export function DocView({
  model,
  onSelect,
  selected,
  edited,
}: {
  model: DocModel;
  onSelect?: (index: number) => void;
  selected?: number | null;
  /** text typed in the editor, by paragraph index */
  edited?: ReadonlyMap<number, string>;
}): ReactElement {
  return (
    <div className="doc-scroll" style={{ height: '100%' }}>
      <div className="doc-page">
        {model.blocks.map((block, index) => {
          const editedText = edited?.get(index);
          return (
            <ClickableBlock
              key={block.index}
              className={`blk ${selected === index ? 'sel' : ''} ${editedText === undefined ? '' : 'b-mod'}`}
              onActivate={() => onSelect?.(index)}
            >
              <BlockShell block={block}>
                {editedText === undefined ? <RunsText block={block} /> : editedText}
              </BlockShell>
            </ClickableBlock>
          );
        })}
      </div>
    </div>
  );
}
