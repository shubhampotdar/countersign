/**
 * The single-person on-ramp: drop two copies of a file you already have and
 * see what changed. Files are compared in memory on this machine and never stored.
 */
import { useEffect, useRef, useState, type ReactElement } from 'react';
import {
  ArrowLeftRight,
  FileSpreadsheet,
  FileText,
  Loader2,
  Lock,
  RotateCcw,
  Upload,
  Wand2,
} from 'lucide-react';
import type { FileKind } from '../../engine/browser';
import type { CompareResult } from '../../shared/api-types';
import { api, errorMessage, fetchFile } from '../api';
import { DocDiffView } from '../components/doc-diff/DocDiffView';
import { FileDrop } from '../components/FileDrop';
import { KindChips } from '../components/Kinds';
import { ErrorBox } from '../components/ui';
import { XlsxDiffView } from '../components/xlsx-diff/XlsxDiffView';
import { useCrumbs } from '../crumbs';
import { fmtBytes } from '../format';

/** The demo's sample pairs, earlier copy first; the server serves them from its demo-files folder. */
const SAMPLE_FILES: Record<FileKind, [string, string]> = {
  xlsx: ['Harbor Way Model - as sent.xlsx', 'Harbor Way Model - edited.xlsx'],
  docx: ['Office Lease - as sent to tenant.docx', 'Office Lease - tenant comments.docx'],
};
const OFFICE_FILE = /\.(xlsx|docx)$/i;

/**
 * Two files dropped at once, oldest first by modification time (the usual
 * order of "as sent" and "edited"); null unless there are at least two.
 */
function pairOf(files: FileList): [File, File] | null {
  const office = [...files].filter((f) => OFFICE_FILE.test(f.name));
  if (office.length < 2) return null;
  const [first, second] = office;
  return first.lastModified <= second.lastModified ? [first, second] : [second, first];
}

export function ComparePage(): ReactElement {
  useCrumbs([{ label: 'Compare two files' }]);
  const [earlier, setEarlier] = useState<File | null>(null);
  const [later, setLater] = useState<File | null>(null);
  const [result, setResult] = useState<CompareResult | null>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const inFlight = useRef<AbortController | null>(null);

  useEffect(() => () => inFlight.current?.abort(), []);

  /** Show these two files, and compare them once both are there; a newer choice cancels an older comparison. */
  const showFiles = (first: File | null, second: File | null): void => {
    setEarlier(first);
    setLater(second);
    inFlight.current?.abort();
    if (!first || !second) {
      setBusy(false);
      return;
    }
    const request = new AbortController();
    inFlight.current = request;
    setBusy(true);
    setError(null);
    setResult(null);
    const form = new FormData();
    form.append('a', first);
    form.append('b', second);
    api<CompareResult>('/compare', { form, signal: request.signal })
      .then((compared) => {
        if (!request.signal.aborted) setResult(compared);
      })
      .catch((e: unknown) => {
        if (!request.signal.aborted) setError(errorMessage(e));
      })
      .finally(() => {
        if (!request.signal.aborted) setBusy(false);
      });
  };
  /** Both files dropped on one box: take them as the pair. */
  const dropBoth = (files: FileList): boolean => {
    const pair = pairOf(files);
    if (pair) showFiles(...pair);
    return pair !== null;
  };
  const sample = async (kind: FileKind): Promise<void> => {
    try {
      const [first, second] = await Promise.all(
        SAMPLE_FILES[kind].map((name) =>
          fetchFile(`/demo-files/${encodeURIComponent(name)}`, name),
        ),
      );
      showFiles(first, second);
    } catch (e) {
      setError(errorMessage(e));
    }
  };
  const reset = (): void => {
    showFiles(null, null);
    setResult(null);
    setError(null);
  };

  return (
    <div className={`page ${result ? 'wide' : ''}`}>
      <div className="ph" style={{ marginBottom: 14 }}>
        <div className="grow">
          <h1>Compare two files</h1>
          <div className="sub">
            Two versions of the same workbook or document: see exactly which inputs, formulas and
            clauses changed, and what only recalculated. No workspace or sign-up needed.
          </div>
        </div>
        {earlier || later ? (
          <div className="actions">
            <button
              type="button"
              className="btn"
              disabled={!earlier || !later}
              onClick={() => showFiles(later, earlier)}
            >
              <ArrowLeftRight size={15} /> Swap
            </button>
            <button type="button" className="btn" onClick={reset}>
              <RotateCcw size={15} /> Start over
            </button>
          </div>
        ) : null}
      </div>
      <div className="compare-zones">
        <Zone
          label="Earlier version"
          file={earlier}
          onFile={(file) => showFiles(file, later)}
          onMany={dropBoth}
          testId="compare-a"
        />
        <div className="compare-arrow">→</div>
        <Zone
          label="Later version"
          file={later}
          onFile={(file) => showFiles(earlier, file)}
          onMany={dropBoth}
          testId="compare-b"
        />
      </div>
      {!earlier && !later ? (
        <div className="row mt small muted" style={{ flexWrap: 'wrap' }}>
          <Lock size={13} /> Files are compared in memory and are not stored. Tip: drop both files
          at once on either box.
          <span className="grow" />
          <button
            type="button"
            className="btn sm"
            onClick={() => void sample('xlsx')}
            data-testid="sample-xlsx"
          >
            <Wand2 size={13} /> Try two sample workbooks
          </button>
          <button
            type="button"
            className="btn sm"
            onClick={() => void sample('docx')}
            data-testid="sample-docx"
          >
            <Wand2 size={13} /> Try two sample documents
          </button>
        </div>
      ) : null}
      {busy ? (
        <div className="empty row" style={{ justifyContent: 'center' }}>
          <Loader2 size={16} className="spin" /> Comparing…
        </div>
      ) : null}
      {error ? (
        <div className="mt">
          <ErrorBox error={error} />
        </div>
      ) : null}
      {result ? <ResultView result={result} /> : null}
    </div>
  );
}

function ResultView({ result }: { result: CompareResult }): ReactElement {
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

function Zone({
  label,
  file,
  onFile,
  onMany,
  testId,
}: {
  label: string;
  file: File | null;
  onFile: (file: File) => void;
  onMany: (files: FileList) => boolean;
  testId: string;
}): ReactElement {
  const take = (files: FileList): void => {
    if (onMany(files)) return;
    const first = files.item(0);
    if (first) onFile(first);
  };
  return (
    <FileDrop
      accept=".xlsx,.docx"
      multiple
      className={`compare-zone ${file ? 'has' : ''}`}
      inputTestId={testId}
      onFiles={take}
    >
      <div
        className="tiny bold muted"
        style={{ letterSpacing: '0.05em', textTransform: 'uppercase' }}
      >
        {label}
      </div>
      {file ? (
        <div className="mt-sm">
          <b style={{ color: 'var(--text)' }}>{file.name}</b>
          <div className="small">{fmtBytes(file.size)}</div>
        </div>
      ) : (
        <div className="mt-sm">
          <Upload size={20} />
          <div>Drop an .xlsx or .docx here, or click to choose</div>
        </div>
      )}
    </FileDrop>
  );
}
