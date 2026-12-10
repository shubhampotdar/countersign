/**
 * Change requests across every workspace you are in, newest first: by words in the title, by
 * status, and by whose they are (opened by you, or asked of you). The choices live in the
 * address, so a search survives a reload and can be shared.
 */
import { useState, type ReactElement } from 'react';
import { useLocation, useSearchParams } from 'react-router-dom';
import type { RequestStatus } from '../../../shared/api/records';
import type { z } from 'zod';
import { searchChangeRequests, type ChangeRequestFilter } from '../../../shared/api/workspaces';
import { usePages } from '../../api/usePages';
import { MoreButton } from '../../components/MoreButton';
import { Empty, ErrorState } from '../../components/states';
import { useCrumbs } from '../../crumbs';
import { KnownPeople } from '../../people';
import { useSession } from '../../session';
import { RequestRow } from '../workspace/RequestsTab';

const STATUSES: readonly RequestStatus[] = ['open', 'merged', 'closed'];
type Whose = 'author' | 'reviewer';
const WHOSE: readonly Whose[] = ['author', 'reviewer'];
/** the filter as written in a request's address */
type Filter = z.input<typeof ChangeRequestFilter>;

/** marks an address this page wrote itself, so the words box does not take back its own words */
const FROM_THIS_PAGE = { fromSearchPage: true };

function wroteItself(state: unknown): boolean {
  return typeof state === 'object' && state !== null && 'fromSearchPage' in state;
}

/**
 * The words box owns its text and the address follows it. The router applies each change of
 * address as a transition, after the keystroke: a box that showed the address would be put back to
 * the last one reached, and a letter typed before then would be lost. The box takes words from the
 * address only when it changes from elsewhere (a link, Back, a reload).
 */
function useWordsBox(params: URLSearchParams): [string, (words: string) => void] {
  const location = useLocation();
  const inAddress = params.get('q') ?? '';
  const [words, setWords] = useState(inAddress);
  const [followed, setFollowed] = useState(location.key);
  if (location.key !== followed) {
    setFollowed(location.key);
    if (!wroteItself(location.state)) setWords(inAddress);
  }
  return [words, setWords];
}

function oneOf<T extends string>(options: readonly T[], value: string | null): T | undefined {
  return options.find((option) => option === value);
}

/** The filter as the server takes it, from the address; empty choices are left out. */
function filterOf(params: URLSearchParams, me: string): Filter {
  const filter: Filter = {};
  const q = params.get('q')?.trim();
  if (q) filter.q = q;
  const status = oneOf(STATUSES, params.get('status'));
  if (status) filter.status = status;
  const whose = oneOf(WHOSE, params.get('whose'));
  if (whose) filter[whose] = me;
  return filter;
}

export function SearchPage(): ReactElement {
  useCrumbs([{ label: 'Find change requests' }]);
  const { userId } = useSession();
  const [params, setParams] = useSearchParams();
  const [words, setWords] = useWordsBox(params);
  const results = usePages(searchChangeRequests, { query: filterOf(params, userId) });
  const choose = (name: string, value: string): void =>
    setParams(
      (was) => {
        const next = new URLSearchParams(was);
        if (value) next.set(name, value);
        else next.delete(name);
        return next;
      },
      // each letter typed is not a place to come back to with Back
      { replace: true, state: FROM_THIS_PAGE },
    );
  return (
    <div className="page" style={{ maxWidth: 980 }}>
      <div className="ph">
        <h1>Find change requests</h1>
      </div>
      <div className="card">
        <div className="card-h row wrap" style={{ gap: 8 }}>
          <input
            className="input grow"
            type="search"
            aria-label="Words in the title"
            placeholder="Words in the title…"
            value={words}
            onChange={(e) => {
              setWords(e.target.value);
              choose('q', e.target.value);
            }}
          />
          <select
            className="select"
            aria-label="Status"
            value={oneOf(STATUSES, params.get('status')) ?? ''}
            onChange={(e) => choose('status', e.target.value)}
          >
            <option value="">Any status</option>
            <option value="open">Open</option>
            <option value="merged">Merged</option>
            <option value="closed">Closed</option>
          </select>
          <select
            className="select"
            aria-label="Whose"
            value={oneOf(WHOSE, params.get('whose')) ?? ''}
            onChange={(e) => choose('whose', e.target.value)}
          >
            <option value="">Anyone’s</option>
            <option value="author">Opened by me</option>
            <option value="reviewer">Asked of me to review</option>
          </select>
        </div>
        {results.error && !results.items ? (
          <div className="card-b">
            <ErrorState error={results.error} onRetry={results.reload} />
          </div>
        ) : null}
        <KnownPeople users={results.users}>
          <div className="list" aria-live="polite" aria-busy={results.items === null}>
            {results.items?.length === 0 ? <Empty>No change requests match.</Empty> : null}
            {results.items?.map((request) => (
              <RequestRow
                key={request.id}
                request={request}
                workspaceName={request.workspace.name}
              />
            ))}
          </div>
        </KnownPeople>
        <MoreButton more={results.more} busy={results.loadingMore} error={results.error} />
      </div>
    </div>
  );
}
