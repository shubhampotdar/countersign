/**
 * The version that arrived while the person was working, learnt when the server refuses their
 * input for it (409 `head_moved`): the draft is read again for its newest version, so the page
 * can name it, say who added it, and offer it.
 */
import { useState } from 'react';
import { getDraft } from '../../../shared/api/drafts';
import type { UsersById, VersionView } from '../../../shared/api/records';
import { call } from '../../api/call';
import { conflictReason, type ApiError } from '../../api/client';

export interface NewerVersion {
  /** the version that arrived, once a refusal named one; null before, and once dealt with */
  newer: VersionView | null;
  /** the draft's people as read with it: its author may be missing from the page's own */
  people: UsersById;
  /** for useAction's `handled`: true for a refusal because a newer version arrived */
  learn: (error: ApiError) => boolean;
  clear: () => void;
}

export function useNewerVersion(draftId: number): NewerVersion {
  const [newer, setNewer] = useState<VersionView | null>(null);
  const [people, setPeople] = useState<UsersById>({});
  const learn = (error: ApiError): boolean => {
    // only a newer version is named as one; a draft that closed meanwhile is said in the server's words
    if (conflictReason(error) !== 'head_moved') return false;
    // no toast: the page names the version, who added it and what to do, where the server's
    // general advice (make the change again) would contradict it
    void call(getDraft, { params: { id: draftId } })
      .then((fresh) => {
        setPeople(fresh.users);
        setNewer(fresh.head);
      })
      .catch(() => undefined);
    return true;
  };
  return { newer, people, learn, clear: () => setNewer(null) };
}
