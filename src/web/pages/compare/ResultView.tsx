/** Two compared files: the summary line, the kinds of change, and the full comparison. */
import type { ReactElement } from 'react';
import { FileSpreadsheet, FileText } from 'lucide-react';
import type { CompareResult } from '../../../shared/api/workspaces';
import { DocDiffView } from '../../components/doc-diff/DocDiffView';
import { KindChips } from '../../components/Kinds';
import { XlsxDiffView } from '../../components/xlsx-diff/XlsxDiffView';

export function ResultView({ result }: { result: CompareResult }): ReactElement {
  return (
    <div className="mt" data-testid="compare-result">
      <div className="card mb">
        <div className="card-b row" style={{ flexWrap: 'wrap' }}>
          {result.kind === 'xlsx' ? (
            <FileSpreadsheet size={18} color="#1d7a45" />
          ) : (
            <FileText size={18} color="#2f5cb5" />
          )}
          <b style={{ fontSize: 15 }} data-testid="compare-summary">
            {result.diff.summary}
          </b>
          <span className="grow" />
          <span className="small muted">
            {result.names.a} → {result.names.b} · compared in {result.ms} ms · nothing stored
          </span>
        </div>
        <div className="card-b" style={{ paddingTop: 0 }}>
          <KindChips kind={result.kind} counts={result.diff.counts} testId="compare-kinds" />
        </div>
      </div>
      {result.kind === 'xlsx' ? (
        <XlsxDiffView diff={result.diff} before={result.before} after={result.after} />
      ) : (
        <DocDiffView diff={result.diff} before={result.before} after={result.after} />
      )}
    </div>
  );
}
