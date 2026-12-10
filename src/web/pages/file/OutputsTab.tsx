/** The key outputs of a workbook: what each reads on Main now, and removing one. */
import type { ReactElement } from 'react';
import { Gauge, Trash2 } from 'lucide-react';
import type { KeyOutputValue } from '../../../shared/api/files';
import { T } from '../../../shared/glossary';

export function OutputsTab({
  mainNumber,
  outputs,
  onRemove,
}: {
  mainNumber: number;
  outputs: KeyOutputValue[];
  /** absent when this person may not choose key outputs */
  onRemove?: (outputId: number) => Promise<boolean>;
}): ReactElement {
  return (
    <div className="card" data-testid="outputs-card">
      <div className="card-h">
        <Gauge size={16} />
        <h3 className="grow">Key outputs</h3>
        <span className="small muted">
          Values on {T.main} version {mainNumber}
        </span>
      </div>
      <div className="card-b small muted" style={{ paddingBottom: 0 }}>
        The numbers reviewers care about. Every draft and change request shows how they move, and
        the workspace’s sign-off rule watches them. To add one, select a cell on the {T.main} tab
        and choose <b>Make this a key output</b>. They follow their cell when rows are inserted or
        deleted.
      </div>
      <table className="impact-table" style={{ marginTop: 12 }}>
        <thead>
          <tr>
            <th>Label</th>
            <th>Cell</th>
            <th className="num">Value now</th>
            <th aria-hidden />
          </tr>
        </thead>
        <tbody>
          {outputs.length === 0 ? (
            <tr>
              <td colSpan={4} className="muted">
                No key outputs yet.
              </td>
            </tr>
          ) : null}
          {outputs.map((output) => (
            <tr key={output.id} data-testid="output-row">
              <td className="bold">{output.label}</td>
              <td className="mono">
                {output.reading ? (
                  `${output.reading.sheet}!${output.reading.addr}`
                ) : (
                  <span className="warn-text">cell no longer found</span>
                )}
              </td>
              <td className="num bold">{output.reading?.text ?? '—'}</td>
              <td className="num">
                {onRemove ? (
                  <button
                    type="button"
                    className="btn sm ghost"
                    title="Remove"
                    aria-label={`Remove ${output.label}`}
                    onClick={() => void onRemove(output.id)}
                  >
                    <Trash2 size={13} />
                  </button>
                ) : null}
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
