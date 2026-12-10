/** "Last changed by": who last changed a cell or paragraph on Main, and in which change request. */
import type { ReactElement } from 'react';
import { History } from 'lucide-react';
import { blame as blameEndpoint } from '../../shared/api/files';
import { T } from '../../shared/glossary';
import { useApi } from '../api/hooks';
import { Person, Time } from './ui';

/** A cell of a workbook, or a paragraph (0-based block index) of a document. */
export type BlameTarget = { sheet: string; r: number; c: number } | { block: number };

function blameQuery(target: BlameTarget): Record<string, string> {
  if ('block' in target) return { block: String(target.block) };
  return { sheet: target.sheet, r: String(target.r), c: String(target.c) };
}

export function Blame({
  fileId,
  target,
}: {
  fileId: number;
  target: BlameTarget;
}): ReactElement | null {
  const {
    data: blame,
    error,
    loading,
  } = useApi(blameEndpoint, { params: { id: fileId }, query: blameQuery(target) });
  if (loading) return <div className="small muted">Looking up history…</div>;
  // no history (or none that could be read) is simply not shown
  if (error || !blame) return null;
  return (
    <div className="valbox small" data-testid="blame">
      <div className="row" style={{ gap: 6 }}>
        <History size={13} /> <span className="muted">{T.lastChangedBy}</span>
      </div>
      <div className="mt-sm">
        <Person id={blame.author.id} /> in{' '}
        {blame.cr ? (
          <a href={`/cr/${blame.cr.id}`}>
            #{blame.cr.number} {blame.cr.title}
          </a>
        ) : (
          <>version {blame.version.number}</>
        )}
      </div>
      <div className="muted tiny mt-sm">
        Main version {blame.version.number} · <Time iso={blame.version.createdAt} />
      </div>
    </div>
  );
}
