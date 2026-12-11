/**
 * What is known of a keyed write whose answer was lost (api/keyed-attempt.ts), said where the
 * person sent it: being checked, cannot tell (with Check again, which asks the server), nothing
 * written, or done for something the person can no longer open. Nothing while there is no word.
 */
import type { ReactElement } from 'react';
import { RefreshCw } from 'lucide-react';
import type { AttemptOutcome } from '../api/keyed-attempt';

export function AttemptNotice({
  outcome,
  onCheckAgain,
  what,
  testId,
}: {
  outcome: AttemptOutcome;
  onCheckAgain: () => void;
  /** the write, as the person would name it: "merge", "upload", "new file" */
  what: string;
  testId: string;
}): ReactElement | null {
  switch (outcome.state) {
    case 'none':
      return null;
    case 'checking':
      return (
        <output className="banner info small" data-testid={`${testId}-checking`}>
          Checking whether your {what} went through…
        </output>
      );
    case 'not-made':
      return (
        <div className="banner warn small" role="alert" data-testid={`${testId}-not-made`}>
          Your {what} did not go through: the server says nothing was done. You can send it again.
        </div>
      );
    case 'out-of-reach':
      return (
        <div className="banner warn small" role="alert" data-testid={`${testId}-out-of-reach`}>
          {outcome.words}
        </div>
      );
    case 'unknown':
      return (
        <div className="banner warn small" role="alert" data-testid={`${testId}-unknown`}>
          <div>
            {outcome.words}{' '}
            <button
              type="button"
              className="btn sm"
              onClick={onCheckAgain}
              data-testid={`${testId}-check-again`}
            >
              <RefreshCw size={13} /> Check again
            </button>
          </div>
        </div>
      );
  }
}
