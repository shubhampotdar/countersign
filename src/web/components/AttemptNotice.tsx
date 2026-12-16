/**
 * What is known of a keyed write whose answer was lost (api/keyed-attempt.ts), said where the
 * person sent it: being checked, cannot tell (with Check again, which asks the server), not made
 * so far (sending again is safe), or done for something the person can no longer open. Nothing while there is no word.
 */
import type { MouseEvent, ReactElement } from 'react';
import { RefreshCw } from 'lucide-react';
import { CANNOT_TELL, cannotTell, MAY_BE_FORGOTTEN, mayBeForgotten } from '../api/client';
import type { AttemptOutcome } from '../api/keyed-attempt';
import { focusIfLost } from './focus-landing';

const FOCUSABLE = 'a[href], button, input, select, textarea, [tabindex]:not([tabindex="-1"])';

/**
 * Clears the notice, whose button then goes from the page: focus moves to the first control after
 * the notice, where the person was, rather than dropping to the page's body.
 */
function clearing(onClear: () => void): (event: MouseEvent<HTMLButtonElement>) => void {
  return (event) => {
    const notice = event.currentTarget.closest('.banner');
    const after = notice
      ? [...document.querySelectorAll<HTMLElement>(FOCUSABLE)].find(
          (element) =>
            !notice.contains(element) &&
            Boolean(notice.compareDocumentPosition(element) & Node.DOCUMENT_POSITION_FOLLOWING),
        )
      : undefined;
    onClear();
    // once the notice is gone from the page
    setTimeout(() => focusIfLost(after), 0);
  };
}

export function AttemptNotice({
  outcome,
  onCheckAgain,
  onClear,
  what,
  kept,
  check,
  testId,
}: {
  outcome: AttemptOutcome;
  onCheckAgain: () => void;
  /** the person has looked and needs the notice no more (the attempt's `end`) */
  onClear: () => void;
  /** the write, as the person would name it: "merge", "upload", "new file" */
  what: string;
  /** what the person entered that is still here, as a sentence; none for a press of a button */
  kept?: string;
  /** where to see what is there now, for a write the server may no longer remember */
  check?: { look?: string; link?: { words: string; href: string } };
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
          Your {what} has not gone through so far. You can send it again: it will be made only once.
        </div>
      );
    case 'out-of-reach':
      return (
        <div className="banner warn small" role="alert" data-testid={`${testId}-out-of-reach`}>
          {outcome.words}
        </div>
      );
    case 'unknown':
      // sent too long ago: asking again would only say "none" again, so where to look instead
      if (outcome.words === MAY_BE_FORGOTTEN) {
        return (
          <div className="banner warn small" role="alert" data-testid={`${testId}-unknown`}>
            <div>
              {/* with a link to look at, the words point at it rather than name another place */}
              {mayBeForgotten(
                what,
                check?.look ?? (check?.link ? 'what is there now' : undefined),
              )}{' '}
              {check?.link ? (
                <a className="btn sm" href={check.link.href} data-testid={`${testId}-see`}>
                  {check.link.words}
                </a>
              ) : null}{' '}
              {/* asking the server again would only say the same: once looked into, it is cleared */}
              <button
                type="button"
                className="btn sm ghost"
                onClick={clearing(onClear)}
                data-testid={`${testId}-clear`}
              >
                I have checked
              </button>
            </div>
          </div>
        );
      }
      return (
        <div className="banner warn small" role="alert" data-testid={`${testId}-unknown`}>
          <div>
            {outcome.words === CANNOT_TELL ? cannotTell(what, kept) : outcome.words}{' '}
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
