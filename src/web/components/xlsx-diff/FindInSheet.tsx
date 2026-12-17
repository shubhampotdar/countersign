/**
 * The search box of Find in this sheet, above the grid. It searches once typing pauses; Enter
 * goes to the next match and Shift+Enter to the one before (round from the last to the first),
 * each selected and scrolled to while the focus stays here; Escape closes it. How many matched
 * is said in an <output>, so a screen reader hears it.
 */
import { useEffect, useRef, useState, type ReactElement } from 'react';
import { ChevronDown, ChevronUp, Search, X } from 'lucide-react';
import { shownCount } from '../../format';
import type { Selection } from '../sheet-grid/addresses';
import type { FindAnswer, FindIn } from './find-in-sheet';

/** How long typing pauses before the sheet is searched. */
export const FIND_PAUSE_MS = 300;

type Found =
  | { state: 'idle' }
  | { state: 'finding' }
  | { state: 'failed'; words: string }
  | { state: 'found'; answer: FindAnswer; at: number };

function countText(found: Found): string {
  if (found.state === 'idle') return '';
  if (found.state === 'finding') return 'Finding…';
  if (found.state === 'failed') return `Could not search: ${found.words}`;
  const { answer, at } = found;
  if (answer.count === 0) return 'No matches';
  const all = `${shownCount(answer.count)}${answer.more ? '+' : ''}`;
  const stepped =
    answer.places.length < answer.count
      ? ` (the first ${shownCount(answer.places.length)} are stepped through)`
      : '';
  return `${at + 1} of ${all}${stepped}`;
}

export function FindInSheet({
  find,
  onGo,
  onClose,
}: {
  find: FindIn;
  /** select a match and scroll to it */
  onGo: (place: Selection) => void;
  onClose: () => void;
}): ReactElement {
  const [words, setWords] = useState('');
  const [found, setFound] = useState<Found>({ state: 'idle' });
  const box = useRef<HTMLInputElement>(null);
  useEffect(() => {
    box.current?.focus();
  }, []);
  // the latest callbacks, so a search started before a render goes where the page is now
  const latest = useRef({ find, onGo });
  useEffect(() => {
    latest.current = { find, onGo };
  });
  useEffect(() => {
    if (!words.trim()) return;
    let gone = false;
    const timer = window.setTimeout(() => {
      setFound({ state: 'finding' });
      // trimmed here for both searches, the server's and the one in the page
      latest.current.find(words.trim()).then(
        (answer) => {
          if (gone) return;
          setFound({ state: 'found', answer, at: 0 });
          if (answer.places[0]) latest.current.onGo(answer.places[0]);
        },
        (error: unknown) => {
          if (!gone)
            setFound({
              state: 'failed',
              words: error instanceof Error ? error.message : String(error),
            });
        },
      );
    }, FIND_PAUSE_MS);
    return () => {
      gone = true;
      window.clearTimeout(timer);
    };
  }, [words]);

  const step = (by: 1 | -1): void => {
    if (found.state !== 'found' || found.answer.places.length === 0) return;
    const { places } = found.answer;
    const at = (found.at + by + places.length) % places.length;
    setFound({ ...found, at });
    onGo(places[at]);
  };
  const canStep = found.state === 'found' && found.answer.places.length > 1;
  return (
    <search className="find-bar" data-testid="find-bar">
      <Search size={14} aria-hidden />
      <input
        ref={box}
        type="search"
        aria-label="Find in this sheet"
        placeholder="Find in this sheet"
        value={words}
        onChange={(e) => {
          setWords(e.target.value);
          if (!e.target.value.trim()) setFound({ state: 'idle' });
        }}
        onKeyDown={(e) => {
          if (e.key === 'Enter') {
            e.preventDefault();
            step(e.shiftKey ? -1 : 1);
          } else if (e.key === 'Escape') {
            e.preventDefault();
            onClose();
          }
        }}
      />
      {/* the count and its buttons move as one, so Close never ends up alone on a line */}
      <span className="find-steps">
        <output className="small muted" data-testid="find-count">
          {countText(found)}
        </output>
        <button
          type="button"
          className="btn sm ghost"
          aria-label="Previous match"
          aria-disabled={!canStep || undefined}
          onClick={() => step(-1)}
        >
          <ChevronUp size={14} />
        </button>
        <button
          type="button"
          className="btn sm ghost"
          aria-label="Next match"
          aria-disabled={!canStep || undefined}
          onClick={() => step(1)}
        >
          <ChevronDown size={14} />
        </button>
        <button type="button" className="btn sm ghost" aria-label="Close find" onClick={onClose}>
          <X size={14} />
        </button>
      </span>
    </search>
  );
}
