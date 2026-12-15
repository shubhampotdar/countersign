/** The browsers where you are signed in, to sign out of one you no longer use, or all but this. */
import type { ReactElement } from 'react';
import {
  endOtherSessions,
  endSession,
  listSessions,
  type Session,
} from '../../../shared/api/sessions';
import { call } from '../../api/call';
import { useAction } from '../../api/hooks';
import { usePages } from '../../api/usePages';
import { ErrorState } from '../../components/states';
import { Time } from '../../components/ui';
import { plural } from '../../format';
import { useToast } from '../../toast';
import { useFocusAfterRemoval } from '../../components/useFocusAfterRemoval';
import { MoreButton } from '../../components/MoreButton';
import { BusyButton } from '../../components/BusyButton';

export function SessionsSection(): ReactElement {
  const toast = useToast();
  const sessions = usePages(listSessions, {});
  const ending = useAction();
  const { headingRef, removed } = useFocusAfterRemoval<HTMLHeadingElement>();
  const end = (session: Session): Promise<boolean> =>
    ending.run(async () => {
      await call(endSession, { params: { id: session.id } });
      toast('ok', 'Signed out of that browser');
      removed();
      sessions.reload();
    });
  const endOthers = (): Promise<boolean> =>
    ending.run(async () => {
      const { ended } = await call(endOtherSessions);
      toast(
        'ok',
        ended
          ? `Signed out of ${plural(ended, 'other browser')}`
          : 'No other browser was signed in',
      );
      sessions.reload();
    });
  return (
    <div data-testid="sessions">
      <div className="card-b row">
        <span className="grow small muted">
          Signing in on a browser starts a session. It ends when you sign out, after a while unused,
          or when you or an administrator end it here.
        </span>
        <BusyButton
          type="button"
          className="btn sm"
          busy={ending.busy}
          failed={ending.failed}
          onClick={() => void endOthers()}
        >
          Sign out everywhere else
        </BusyButton>
      </div>
      {sessions.error && !sessions.items ? (
        <div className="card-b">
          <ErrorState error={sessions.error} onRetry={sessions.reload} />
        </div>
      ) : null}
      <div className="card-h">
        <h3 className="grow" ref={headingRef} tabIndex={-1}>
          Browsers you are signed in on
        </h3>
      </div>
      <div className="list">
        {sessions.items?.map((session) => (
          <div className="list-item" key={session.id}>
            <div className="grow" style={{ minWidth: 0 }}>
              <div className="bold">
                {session.device || 'Unknown browser'}{' '}
                {session.current ? <span className="tag">This browser</span> : null}
              </div>
              <div className="small muted">
                {session.address} · last used <Time iso={session.lastSeenAt} /> · ends{' '}
                <Time iso={session.expiresAt} />
              </div>
            </div>
            {session.current ? null : (
              <BusyButton
                type="button"
                className="btn sm ghost"
                busy={ending.busy}
                failed={ending.failed}
                aria-label={`Sign out of ${session.device || 'this unknown browser'}, last used from ${session.address}`}
                onClick={() => void end(session)}
              >
                Sign out
              </BusyButton>
            )}
          </div>
        ))}
        <MoreButton more={sessions.more} busy={sessions.loadingMore} />
      </div>
    </div>
  );
}
