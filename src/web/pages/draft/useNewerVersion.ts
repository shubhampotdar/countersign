/**
 * The version that arrived while the person was working, learnt when the server refuses their
 * input for it (409 `head_moved`): the draft is read again for its newest version, so the page
 * can name it, say who added it, and offer it.
 */
import { useState } from 'react';
import { getDraft } from '../../../shared/api/drafts';
import type { VersionView } from '../../../shared/api/records';
import { call } from '../../api/call';
import { conflictReason, type ApiError } from '../../api/client';
import { useToast } from '../../toast';

export interface NewerVersion {
  /** the version that arrived, once a refusal named one; null before, and once dealt with */
  newer: VersionView | null;
  /** for useAction's `handled`: true for a refusal because a newer version arrived */
  learn: (error: ApiError) => boolean;
  clear: () => void;
}

export function useNewerVersion(draftId: number): NewerVersion {
  const toast = useToast();
  const [newer, setNewer] = useState<VersionView | null>(null);
  const learn = (error: ApiError): boolean => {
    // only a newer version is named as one; a draft that closed meanwhile is said in the server's words
    if (conflictReason(error) !== 'head_moved') return false;
    toast('error', error.message);
    void call(getDraft, { params: { id: draftId } })
      .then((fresh) => setNewer(fresh.head))
      .catch(() => undefined);
    return true;
  };
  return { newer, learn, clear: () => setNewer(null) };
}
