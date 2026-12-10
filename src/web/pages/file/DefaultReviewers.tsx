/**
 * Who is asked to review every change request opened on this file (the author of one is left
 * out of its reviewers by the server). Shown to everyone; changed by those who manage the file,
 * each change saved at once.
 */
import { useState, type ReactElement } from 'react';
import { X } from 'lucide-react';
import { MAX_DEFAULT_REVIEWERS, setDefaultReviewers } from '../../../shared/api/files';
import type { User } from '../../../shared/api/records';
import { call } from '../../api/call';
import { conflictReason } from '../../api/client';
import { useAction } from '../../api/hooks';
import { PersonSearch } from '../../components/mentions/PersonSearch';
import { useFocusAfterRemoval } from '../../components/useFocusAfterRemoval';
import { Avatar } from '../../components/ui';
import { nameOf, usePeople } from '../../people';
import { useToast } from '../../toast';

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
  const toast = useToast();
  // people just found by name, whom the page's own list may not include yet
  const [found, setFound] = useState<Record<string, User>>({});
  const known = (id: string): User | undefined => personOf(id) ?? found[id];
  const [reviewers, setReviewers] = useState(given);
  // the list as the page has it now, after loading again
  const [listed, setListed] = useState(given);
  if (listed !== given) {
    setListed(given);
    setReviewers(given);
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
        onChanged();
      },
      (error) => {
        if (conflictReason(error) !== 'changed_since_shown') return false;
        toast(
          'error',
          `${error.message} The list as it is now is shown: look, then change it again.`,
        );
        onChanged();
        return true;
      },
    );
  if (!manages && reviewers.length === 0) return null;
  return (
    <div className="card mb" data-testid="default-reviewers">
      <div className="card-b col" style={{ gap: 8 }}>
        <div>
          <strong ref={headingRef} tabIndex={-1}>
            Default reviewers
          </strong>{' '}
          <span className="small muted">— asked to review every change request on this file</span>
        </div>
        {reviewers.length === 0 ? (
          <div className="small muted">No one yet.</div>
        ) : (
          <ul className="reviewer-chips">
            {reviewers.map((id) => {
              const name = nameOf(known(id));
              return (
                <li key={id} className="reviewer-chip">
                  <Avatar user={known(id) ?? null} size="sm" /> {name}
                  {manages ? (
                    <button
                      type="button"
                      className="btn ghost sm"
                      aria-label={`Remove ${name}`}
                      disabled={saving.busy}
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
              disabled={saving.busy}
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
