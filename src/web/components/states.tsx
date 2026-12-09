/**
 * What a page or panel shows while its data loads, when loading failed, and when there is nothing
 * to list. Every page uses these, so the three states look and read the same everywhere.
 */
import type { ReactElement, ReactNode } from 'react';
import { Link } from 'react-router-dom';
import { AlertCircle, Loader2 } from 'lucide-react';
import { ApiError } from '../api/client';

export function Loading({ label = 'Loading…' }: { label?: string }): ReactElement {
  return (
    <output className="empty row center">
      <Loader2 size={16} className="spin" /> {label}
    </output>
  );
}

/** Nothing to show yet, said in a sentence that names what would be here. */
export function Empty({ children, small }: { children: ReactNode; small?: boolean }): ReactElement {
  return <div className={`empty ${small ? 'small' : ''}`}>{children}</div>;
}

/** A failure, with the way forward that fits it: try again, or go somewhere that exists. */
export function ErrorState({
  error,
  onRetry,
}: {
  error: ApiError | string;
  /**
   * offered when trying again can help: the server was unreachable or answered strangely, or the
   * session had ended (and the person has signed in again over the page)
   */
  onRetry?: () => void;
}): ReactElement {
  const message = typeof error === 'string' ? error : error.message;
  const retryable =
    error instanceof ApiError &&
    (error.reason === 'network' || error.reason === 'unreadable' || error.reason === 'signed-out');
  const missing = error instanceof ApiError && error.status === 404;
  const requestId = error instanceof ApiError ? error.requestId : null;
  return (
    <div className="banner bad" role="alert">
      <AlertCircle size={18} />
      <div className="grow">
        {message}
        {missing ? (
          <>
            {' '}
            <Link to="/">Go to your workspaces</Link>.
          </>
        ) : null}
        {requestId ? (
          <div className="small request-ref" data-testid="request-id">
            Reference <code>{requestId}</code>
          </div>
        ) : null}
      </div>
      {retryable && onRetry ? (
        <button type="button" className="btn sm" onClick={onRetry}>
          Try again
        </button>
      ) : null}
    </div>
  );
}

/** A whole page that is still loading or failed to: the page frame with one of the states above. */
export function PageState({
  error,
  onRetry,
  label,
}: {
  error: ApiError | null;
  onRetry?: () => void;
  label?: string;
}): ReactElement {
  return (
    <div className="page">
      {error ? <ErrorState error={error} onRetry={onRetry} /> : <Loading label={label} />}
    </div>
  );
}
