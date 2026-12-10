/**
 * What a tab shows once someone else is signed in in this browser (another tab signed out and
 * in): whose page this was, who is signed in now, and one way on, as the person signed in now.
 * Nothing more is sent from the page; what was typed in it stays kept for the person it was.
 */
import type { ReactElement } from 'react';
import { RefreshCw } from 'lucide-react';
import type { Shown } from '../api/client';

export function AnotherPerson({ was, now }: { was: Shown; now: Shown | null }): ReactElement {
  return (
    <div className="page">
      <div className="card" role="alert" data-testid="another-person">
        <h1 tabIndex={-1}>Someone else is signed in now</h1>
        <p>
          This page was {was.name}’s.{' '}
          {now
            ? `${now.name} is now signed in in this browser, from another tab.`
            : 'Nobody is signed in in this browser now: they signed out in another tab.'}{' '}
          Nothing more was sent from this page as {was.name}, and anything {was.name} typed here is
          kept for them.
        </p>
        <button
          type="button"
          className="btn primary"
          data-testid="another-person-reload"
          onClick={() => window.location.reload()}
        >
          <RefreshCw size={14} /> {now ? `Continue as ${now.name}` : 'Reload to sign in'}
        </button>
      </div>
    </div>
  );
}
