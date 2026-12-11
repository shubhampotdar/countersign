/**
 * What a tab shows once someone else is signed in in this browser (another tab signed out and
 * in): whose page this was, who is signed in now, and what happens to what was typed here, taken
 * from what the store actually did. Kept across a reload: one way on, as the person signed in now.
 * Held in this tab only: continuing would lose it, and is said so; signing in again as the tab's
 * person (in another tab) brings the page back as it was, without a reload.
 */
import type { ReactElement } from 'react';
import { RefreshCw } from 'lucide-react';
import type { Shown } from '../api/client';
import { keptAcrossReload, keptAnything } from '../kept';

export function AnotherPerson({ was, now }: { was: Shown; now: Shown | null }): ReactElement {
  const typed = keptAnything(was.id);
  const onlyHere = typed && !keptAcrossReload(was.id);
  const who = now
    ? `${now.name} is now signed in in this browser, from another tab.`
    : 'Nobody is signed in in this browser now: they signed out in another tab.';
  const goOn = now ? `Continue as ${now.name}` : 'Reload to sign in';
  return (
    <div className="page">
      <div className="card" role="alert" data-testid="another-person">
        <h1 tabIndex={-1}>Someone else is signed in now</h1>
        <p>
          This page was {was.name}’s. {who} Nothing more was sent from this page as {was.name}.
          {typed && !onlyHere ? ` What ${was.name} typed here is kept for them.` : null}
        </p>
        {onlyHere ? (
          <p data-testid="another-person-only-here">
            What {was.name} typed here is held only in this tab: this browser is not keeping it (its
            storage is full or turned off). To keep it, sign in again as {was.name} in this browser,
            in another tab: this page then carries on as it was. Continuing here loses it.
          </p>
        ) : null}
        <button
          type="button"
          className={onlyHere ? 'btn danger' : 'btn primary'}
          data-testid="another-person-reload"
          onClick={() => window.location.reload()}
        >
          <RefreshCw size={14} /> {onlyHere ? `${goOn}, and lose what ${was.name} typed` : goOn}
        </button>
      </div>
    </div>
  );
}
