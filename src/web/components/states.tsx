/**
 * What a page or panel shows while its data loads, when loading failed, and when there is nothing
 * to list. Every page uses these, so the three states look and read the same everywhere.
 */
import { useEffect, useState, type ReactElement, type ReactNode } from 'react';
import { Link } from 'react-router-dom';
import { AlertCircle, Loader2 } from 'lucide-react';
import { ApiError } from '../api/client';
import { useHasSession } from '../session';

/** After this long, loading says it is still going, and why when the page knows. */
export const LOADING_SLOW_MS = 3000;

export function Loading({
  label = 'Loading…',
  slowly,
}: {
  label?: string;
  /** why this can take long, said once it has */
  slowly?: string;
}): ReactElement {
  const [slow, setSlow] = useState(false);
  useEffect(() => {
    const timer = setTimeout(() => setSlow(true), LOADING_SLOW_MS);
    return () => clearTimeout(timer);
  }, []);
  return (
    <output className="empty row center">
      <Loader2 size={16} className="spin" />{' '}
      {slow && label === 'Loading…' ? 'Still loading…' : label}
      {slow && slowly ? <span className="muted"> {slowly}</span> : null}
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
  starting = false,
  mayBeHidden = false,
}: {
  error: ApiError | string;
  /**
   * offered when trying again can help: the server was unreachable or answered strangely, or the
   * session had ended (and the person has signed in again over the page)
   */
  onRetry?: () => void;
  /**
   * the app itself could not start: trying again is the only way forward, whatever the failure
   * (a server mid-deploy can answer anything), and there is nowhere else to go
   */
  starting?: boolean;
  /**
   * what failed to load is in a workspace, whose server answers 404 for what you may not see as
   * for what is not there, and cannot say which
   */
  mayBeHidden?: boolean;
}): ReactElement {
  const said = typeof error === 'string' ? error : error.message;
  const retryable =
    starting ||
    (error instanceof ApiError &&
      // a busy server (503) asks to be tried again later, which the message says when
      (error.status === 503 ||
        error.reason === 'network' ||
        error.reason === 'unreadable' ||
        error.reason === 'signed-out'));
  // someone signed out has no workspaces to go to
  const hasSession = useHasSession();
  const missing = hasSession && !starting && error instanceof ApiError && error.status === 404;
  const message =
    missing && mayBeHidden
      ? `${said.replace(/[.!]+$/, '')}, or you do not have access to it.`
      : said;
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

/**
 * A reload that failed while the page still shows what it loaded before: said above the page,
 * which stays, so nothing the person was reading or typing disappears.
 */
export function ReloadFailed({
  error,
  onRetry,
}: {
  error: ApiError | null;
  onRetry: () => void;
}): ReactElement | null {
  return error ? <ErrorState error={error} onRetry={onRetry} /> : null;
}

/** A whole page that is still loading or failed to: the page frame with one of the states above. */
export function PageState({
  error,
  onRetry,
  label,
  slowly,
}: {
  error: ApiError | null;
  onRetry?: () => void;
  label?: string;
  slowly?: string;
}): ReactElement {
  return (
    <div className="page">
      {error ? (
        // every page loaded this way shows something in a workspace (or the list of them)
        <ErrorState error={error} onRetry={onRetry} mayBeHidden />
      ) : (
        <Loading label={label} slowly={slowly} />
      )}
    </div>
  );
}
