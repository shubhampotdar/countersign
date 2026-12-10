/**
 * The single-person on-ramp: drop two copies of a file you already have and
 * see what changed. Files are compared in memory on this machine and never stored.
 */
import { useEffect, useRef, useState, type ReactElement } from 'react';
import { ArrowLeftRight, Lock, RotateCcw, Wand2 } from 'lucide-react';
import type { FileKind } from '../../../engine/browser';
import { downloadDemoFile } from '../../../shared/api/demo';
import { compareFiles, type CompareResult } from '../../../shared/api/workspaces';
import { call } from '../../api/call';
import { errorMessage } from '../../api/client';
import { ErrorState, Loading } from '../../components/states';
import { useCrumbs } from '../../crumbs';
import { ResultView } from './ResultView';
import { Zone } from './Zone';

/** The demo's sample pairs, earlier copy first; the server serves them from examples/. */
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
    const controller = new AbortController();
    inFlight.current = controller;
    setBusy(true);
    setError(null);
    setResult(null);
    const form = new FormData();
    form.append('a', first);
    form.append('b', second);
    call(compareFiles, { form, signal: controller.signal })
      .then((compared) => {
        if (!controller.signal.aborted) setResult(compared);
      })
      .catch((e: unknown) => {
        if (!controller.signal.aborted) setError(errorMessage(e));
      })
      .finally(() => {
        if (!controller.signal.aborted) setBusy(false);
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
          call(downloadDemoFile, { params: { name } }).then((blob) => new File([blob], name)),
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
      {busy ? <Loading label="Comparing…" /> : null}
      {error ? (
        <div className="mt">
          <ErrorState error={error} />
        </div>
      ) : null}
      {result ? <ResultView result={result} /> : null}
    </div>
  );
}
