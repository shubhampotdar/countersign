/**
 * A refusal of a page's main action stays on the page, beside the action, in the server's words
 * (a self-check's problems and its way through included), never only in a toast that goes. While
 * sending the same thing again would be refused the same way, the action is held; once the person
 * changes what they send (`sent` differs) or the state underneath changes, it goes. A refusal
 * because something moved (sending again, after looking, is the way on) is said until the next
 * attempt, and holds nothing.
 */
import { useState, type ReactElement } from 'react';
import { AlertTriangle } from 'lucide-react';
import type { ConflictReason } from '../../shared/api/common';
import { conflictReason, type ApiError } from '../api/client';
import { takeLostFocus } from './focus-landing';

/** Refused because something changed under the page: looking again is the remedy, not waiting. */
const MOVED: ReadonlySet<ConflictReason> = new Set([
  'head_moved',
  'main_moved',
  'changed_since_shown',
  'in_progress',
]);

interface Refused {
  words: string;
  /** what was sent, as `sent` said then */
  sent: string;
  holds: boolean;
}

export interface RefusedHere {
  /** the action is held: the same again would be refused the same way */
  holds: boolean;
  /** the refusal, beside the action; null when there is none to say */
  banner: ReactElement | null;
  /** remembers a refusal of what is sent now */
  say: (error: ApiError) => void;
  /** a new attempt: what was said goes */
  clear: () => void;
}

/** `sent`: what the action sends and the state it acts on, as one string to compare. */
export function useRefusedHere(sent: string, testId = 'refused-here'): RefusedHere {
  const [refused, setRefused] = useState<Refused | null>(null);
  const current = refused && (!refused.holds || refused.sent === sent) ? refused : null;
  return {
    holds: current?.holds ?? false,
    banner: current ? (
      <div
        className="banner warn mb"
        role="alert"
        data-testid={testId}
        tabIndex={-1}
        ref={takeLostFocus}
      >
        <AlertTriangle size={16} />
        <div>{current.words}</div>
      </div>
    ) : null,
    say: (error) => {
      const reason = conflictReason(error);
      setRefused({ words: error.message, sent, holds: reason === null || !MOVED.has(reason) });
    },
    clear: () => setRefused(null),
  };
}
