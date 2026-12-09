/** A read-only document, with who last changed the paragraph picked. */
import type { ReactElement } from 'react';
import type { DocModel } from '../../../engine/browser';
import { Blame } from '../Blame';
import { DocView } from '../doc-diff/DocView';
import { PREVIEW_HEIGHT, useSelectionFor } from './preview';

export function DocPreview({
  model,
  versionId,
  fileId,
  blame,
}: {
  model: DocModel;
  versionId: number;
  fileId: number;
  blame: boolean;
}): ReactElement {
  const [block, setBlock] = useSelectionFor<number>(versionId);
  return (
    <div className="doc-layout" style={{ height: PREVIEW_HEIGHT }}>
      <div className="pane">
        <DocView model={model} onSelect={setBlock} selected={block} />
      </div>
      <div className="pane">
        <div className="pane-h">Paragraph</div>
        <div className="pane-b inspector">
          {block === null ? (
            <div className="small muted">Click a paragraph to see who last changed it.</div>
          ) : (
            <>
              <div className="bold">Paragraph {block + 1}</div>
              <div className="valbox" style={{ fontFamily: 'Georgia, serif' }}>
                {model.blocks[block]?.text}
              </div>
              {blame ? <Blame fileId={fileId} target={{ block }} /> : null}
            </>
          )}
        </div>
      </div>
    </div>
  );
}
