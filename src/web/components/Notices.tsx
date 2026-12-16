/**
 * What the engine had to simplify for a diff or a merge (rows lined up by position on a sheet too
 * large to match, a workbook not recalculated), shown before the result it qualifies, so nobody
 * reads the result without knowing it.
 */
import type { ReactElement } from 'react';
import { AlertTriangle } from 'lucide-react';

export function Notices({
  notices,
  className = '',
  id,
}: {
  notices?: readonly string[];
  className?: string;
  /** for a link to them from elsewhere on the page */
  id?: string;
}): ReactElement | null {
  if (!notices?.length) return null;
  return (
    <div
      className={`banner warn ${className}`}
      id={id}
      // a link elsewhere on the page brings the focus here
      tabIndex={id ? -1 : undefined}
      role="note"
      aria-label="Read this first"
      data-testid="notices"
    >
      <AlertTriangle size={16} />
      {notices.length === 1 ? (
        <div>{notices[0]}</div>
      ) : (
        <ul className="notice-list">
          {notices.map((notice) => (
            <li key={notice}>{notice}</li>
          ))}
        </ul>
      )}
    </div>
  );
}
