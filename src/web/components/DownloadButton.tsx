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
import { BusyButton } from './BusyButton';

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
  /**
   * the accessible name: the words on the button, then what is downloaded (a list of buttons all
   * read as "Download" says nothing)
   */
  label: string;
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
    <BusyButton
      className={className}
      onClick={start}
      busy={busy}
      busyLabel="Downloading…"
      data-testid={testId}
      title={title}
      aria-label={busy ? `${label} (downloading)` : label}
    >
      {children}
    </BusyButton>
  );
}

/**
 * A version's file. Its name says the words on the button, then the file and version
 * ("Download latest: Model.xlsx, version 4").
 */
export function VersionDownload({
  version,
  fileName,
  words,
  icon,
  className,
  testId,
  title,
}: {
  version: { id: number; number: number };
  fileName: string;
  /** what the button says; none for an icon alone, which is then named "Download" */
  words?: string;
  icon?: ReactNode;
  className?: string;
  testId?: string;
  title?: string;
}): ReactElement {
  return (
    <DownloadButton
      get={() => download(downloadVersion, { params: { id: version.id } }, `version-${version.id}`)}
      label={`${words ?? 'Download'}: ${fileName}, version ${version.number}`}
      className={className}
      testId={testId}
      title={title}
    >
      {icon}
      {icon && words ? ' ' : null}
      {words}
    </DownloadButton>
  );
}
