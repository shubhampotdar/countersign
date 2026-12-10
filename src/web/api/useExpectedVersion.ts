/**
 * "The version I started from", for every form that sends one (an upload, an editor's save, a
 * review). It is the version newest on screen when the person's input began, and it never moves by
 * itself: a page that reloads underneath does not carry old input onto a newer version. It moves
 * only when the person says so (`moveTo`), or when their input is sent or dropped (`end`), after
 * which the next input begins from whatever is newest then.
 */
import { useState } from 'react';

export interface ExpectedVersion {
  /** the version the person's input is against */
  id: number;
  /** whether input has begun, so `id` no longer follows the page */
  pinned: boolean;
  /** the person's input begins: it is against the version newest on screen now */
  begin: () => void;
  /** the person chose to put their input on `version` instead */
  moveTo: (version: number) => void;
  /** the input was sent or dropped: the next begins afresh */
  end: () => void;
}

/**
 * `newest`: the version newest on screen. `beganAtOpen`: the input began when the form opened (an
 * editor or a review shows that version's content from the start).
 */
export function useExpectedVersion(newest: number, beganAtOpen = false): ExpectedVersion {
  const [pinnedTo, setPinnedTo] = useState<number | null>(beganAtOpen ? newest : null);
  return {
    id: pinnedTo ?? newest,
    pinned: pinnedTo !== null,
    begin: () => setPinnedTo((was) => was ?? newest),
    moveTo: setPinnedTo,
    end: () => setPinnedTo(null),
  };
}
