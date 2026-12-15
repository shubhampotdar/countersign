/**
 * Who is asked to review every change request opened on this file (the author of one is left
 * out of its reviewers by the server). Shown to everyone; changed by those who manage the file,
 * each change saved at once.
 */
import { useState, type ReactElement } from 'react';
import { AlertTriangle, X } from 'lucide-react';
import { MAX_DEFAULT_REVIEWERS, setDefaultReviewers } from '../../../shared/api/files';
import type { User } from '../../../shared/api/records';
import { call } from '../../api/call';
import { conflictReason } from '../../api/client';
import { useAction } from '../../api/hooks';
import { PersonSearch } from '../../components/mentions/PersonSearch';
import { takeLostFocus } from '../../components/focus-landing';
import { useFocusAfterRemoval } from '../../components/useFocusAfterRemoval';
import { Avatar } from '../../components/ui';
import { nameOf, usePeople } from '../../people';
import { listChanges, rebaseList } from '../../rebase';
import { BusyButton } from '../../components/BusyButton';

/** A change refused because the list changed since it was shown: what it was made on, and to. */
interface Refused {
  words: string;
  shown: string[];
  mine: string[];
}

/** The person's change put on the newest list, waiting for them to save it, and what changed. */
interface Waiting {
  words: string;
  list: string[];
  changes: string[];
}

export function DefaultReviewers({
  fileId,
  workspaceId,
  reviewers: given,
  manages,
  onChanged,
}: {
  fileId: number;
  workspaceId: number;
  reviewers: string[];
  manages: boolean;
  onChanged: () => void;
}): ReactElement | null {
  const personOf = usePeople();
  // people just found by name, whom the page's own list may not include yet
  const [found, setFound] = useState<Record<string, User>>({});
  const known = (id: string): User | undefined => personOf(id) ?? found[id];
  const [reviewers, setReviewers] = useState(given);
  // the list as the page has it now, after loading again
  const [listed, setListed] = useState(given);
  const [refused, setRefused] = useState<Refused | null>(null);
  const [waiting, setWaiting] = useState<Waiting | null>(null);
  if (listed !== given) {
    setListed(given);
    setReviewers(given);
    // a refused change goes on the newest list, item by item, said before it is saved again
    if (refused) {
      const { added, removed } = listChanges(refused.shown, given);
      setWaiting({
        words: refused.words,
        list: rebaseList(refused.shown, refused.mine, given),
        changes: [
          ...added.map((id) => `${nameOf(known(id))} added`),
          ...removed.map((id) => `${nameOf(known(id))} removed`),
        ],
      });
      setRefused(null);
    }
  }
  const saving = useAction();
  const { headingRef, removed } = useFocusAfterRemoval<HTMLElement>();
  const save = (next: string[]): Promise<boolean> =>
    saving.run(
      async () => {
        const saved = await call(setDefaultReviewers, {
          params: { id: fileId },
          // refused if the list changed since it was shown: nobody's change is undone unseen
          body: { reviewers: next, shownReviewers: reviewers },
        });
        // a chip removed takes its button, so focus goes to the heading
        if (saved.reviewers.length < reviewers.length) removed();
        setReviewers(saved.reviewers);
        setWaiting(null);
        onChanged();
      },
      (error) => {
        if (conflictReason(error) !== 'changed_since_shown') return false;
        setRefused({ words: error.message, shown: reviewers, mine: next });
        setWaiting(null);
        onChanged();
        return true;
      },
    );
  if (!manages && reviewers.length === 0) return null;
  // while a change waits on the newest list, the list shown is the one it would save
  const showing = waiting?.list ?? reviewers;
  const locked = saving.busy || waiting !== null;
  return (
    <div className="card mb" data-testid="default-reviewers">
      <div className="card-b col" style={{ gap: 8 }}>
        <div>
          <strong ref={headingRef} tabIndex={-1}>
            Default reviewers
          </strong>{' '}
          <span className="small muted">— asked to review every change request on this file</span>
        </div>
        {waiting ? (
          <div
            className="banner warn col small"
            style={{ gap: 6, alignItems: 'stretch' }}
            role="alert"
            data-testid="reviewers-changed-underneath"
            tabIndex={-1}
            ref={takeLostFocus}
          >
            <span>
              <AlertTriangle size={14} /> {waiting.words} Since you opened the list:{' '}
              {waiting.changes.length ? waiting.changes.join(', ') : 'it was saved again'}. Your
              change is kept on top of that, below; it is not saved yet.
            </span>
            <div className="row" style={{ gap: 8 }}>
              <BusyButton
                type="button"
                className="btn sm primary"
                busy={saving.busy}
                failed={saving.failed}
                onClick={() => void save(waiting.list)}
              >
                Save the list
              </BusyButton>
              <BusyButton
                type="button"
                className="btn sm"
                busy={saving.busy}
                failed={saving.failed}
                onClick={() => setWaiting(null)}
              >
                Leave it as it is now
              </BusyButton>
            </div>
          </div>
        ) : null}
        {showing.length === 0 ? (
          <div className="small muted">No one yet.</div>
        ) : (
          <ul className="reviewer-chips">
            {showing.map((id) => {
              const name = nameOf(known(id));
              return (
                <li key={id} className="reviewer-chip">
                  <Avatar user={known(id) ?? null} size="sm" /> {name}
                  {manages ? (
                    <button
                      type="button"
                      className="btn ghost sm"
                      aria-label={`Remove ${name}`}
                      disabled={locked}
                      onClick={() => void save(reviewers.filter((r) => r !== id))}
                    >
                      <X size={12} aria-hidden />
                    </button>
                  ) : null}
                </li>
              );
            })}
          </ul>
        )}
        {manages && reviewers.length < MAX_DEFAULT_REVIEWERS ? (
          <div style={{ maxWidth: 360 }}>
            <PersonSearch
              label="Add a reviewer"
              workspaceId={workspaceId}
              can="review"
              leaveOut={reviewers}
              disabled={locked}
              onPick={(person) => {
                setFound((was) => ({ ...was, [person.id]: person }));
                void save([...reviewers, person.id]);
              }}
            />
          </div>
        ) : null}
      </div>
    </div>
  );
}
