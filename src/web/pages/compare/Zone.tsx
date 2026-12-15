/** One of the two drop boxes of the compare page: a file chosen, or an invitation to drop one. */
import type { ReactElement } from 'react';
import { Upload } from 'lucide-react';
import { FileDrop } from '../../components/FileDrop';
import { acceptFor, FILE_KINDS } from '../../../engine/browser';
import { fmtBytes } from '../../format';

export function Zone({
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
      accept={acceptFor()}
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
          <div>
            Drop a {FILE_KINDS.xlsx.noun} or {FILE_KINDS.docx.noun} here, or click to choose
          </div>
        </div>
      )}
    </FileDrop>
  );
}
