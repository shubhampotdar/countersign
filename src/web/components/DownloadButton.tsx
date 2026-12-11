/**
 * A download, as a button: the file is fetched through the client like any other call (as the
 * person the tab shows, the answer checked against them), then handed to the browser to save.
 * A plain link would let the browser fetch it on its own, as whoever is signed in by then.
 */
import { useState, type ReactElement, type ReactNode } from 'react';
import { downloadVersion } from '../../shared/api/versions';
import { download } from '../api/call';
import { toApiError } from '../api/client';
import { saveFile } from '../save-file';
import { useToast } from '../toast';

/** Failures something else already says: a session that ended, another person signed in here. */
const SAID_ELSEWHERE = new Set(['cancelled', 'signed-out', 'another-person']);

export function DownloadButton({
  get,
  children,
  className = 'btn',
  testId,
  title,
  label,
}: {
  /** fetches the file to save */
  get: () => Promise<File>;
  children: ReactNode;
  className?: string;
  testId?: string;
  title?: string;
  /** the accessible name, when the content alone does not say what is downloaded */
  label?: string;
}): ReactElement {
  const toast = useToast();
  const [busy, setBusy] = useState(false);
  const start = (): void => {
    setBusy(true);
    get()
      .then(saveFile)
      .catch((e: unknown) => {
        const error = toApiError(e);
        if (!SAID_ELSEWHERE.has(error.reason)) toast('error', error.message);
      })
      .finally(() => setBusy(false));
  };
  return (
    <button
      type="button"
      className={className}
      onClick={start}
      disabled={busy}
      aria-busy={busy}
      data-testid={testId}
      title={title}
      aria-label={label}
    >
      {children}
    </button>
  );
}

/** A version's file. */
export function VersionDownload({
  versionId,
  ...rest
}: { versionId: number } & Omit<Parameters<typeof DownloadButton>[0], 'get'>): ReactElement {
  return (
    <DownloadButton
      get={() => download(downloadVersion, { params: { id: versionId } }, `version-${versionId}`)}
      {...rest}
    />
  );
}
