/**
 * Before edits go on a newer version of the draft, the places it changed too are asked about: each
 * with what it held, what the newer version holds and what was typed, to keep one or the other.
 * Nothing is put on the newer version until every one is chosen; with none, the edits go on at once.
 */
import { useEffect, useRef, useState, type ReactElement } from 'react';
import { AlertTriangle, RefreshCw } from 'lucide-react';
import type { VersionView } from '../../../shared/api/records';
import { takeLostFocus } from '../../components/focus-landing';
import { plural } from '../../format';
import type { BothChanged } from './both-changed';

/** What the editor gives for putting its edits on a newer version. */
export interface PutOnNewer {
  /** the places edited here that the newer version changed too */
  compare: (newer: VersionView) => Promise<BothChanged[]>;
  /** the edits at these places are given up, so the newer version's values stand */
  takeTheirs: (places: readonly string[]) => void;
}

type Asked =
  | { state: 'reading' }
  | { state: 'failed'; words: string }
  | { state: 'choose'; places: BothChanged[] };

interface Latest {
  compare: PutOnNewer['compare'];
  onPut: () => void;
  newer: VersionView;
}

/** Compares the edits with the newer version, and says what it found while the choice is shown. */
function compareWith(
  latest: { readonly current: Latest },
  alive: { readonly current: boolean },
  setAsked: (asked: Asked) => void,
): void {
  latest.current.compare(latest.current.newer).then(
    (places) => {
      if (!alive.current) return;
      if (places.length === 0) latest.current.onPut();
      else setAsked({ state: 'choose', places });
    },
    (error: unknown) => {
      if (alive.current)
        setAsked({ state: 'failed', words: error instanceof Error ? error.message : '' });
    },
  );
}

/** A value as it reads in the list: an empty cell or paragraph says so. */
function shown(value: string): string {
  return value === '' ? '(empty)' : value;
}

export function BothChangedChoice({
  newer,
  putOn,
  onPut,
  onCancel,
}: {
  newer: VersionView;
  putOn: PutOnNewer;
  /** every place chosen (or none to choose): the edits go on the newer version */
  onPut: () => void;
  onCancel: () => void;
}): ReactElement | null {
  const [asked, setAsked] = useState<Asked>({ state: 'reading' });
  const [kept, setKept] = useState<Readonly<Record<string, 'yours' | 'theirs'>>>({});
  // the editor's compare and onPut are made anew each time it draws: the newest are used, and
  // the comparison is asked once (and again on Try again), not on every draw; a newer version is
  // another choice, drawn afresh (DraftMoved keys it by the version)
  const latest = useRef<Latest>({ compare: putOn.compare, onPut, newer });
  useEffect(() => {
    latest.current = { compare: putOn.compare, onPut, newer };
  });
  const alive = useRef(true);
  useEffect(() => {
    alive.current = true;
    compareWith(latest, alive, setAsked);
    return () => {
      alive.current = false;
    };
  }, []);

  if (asked.state === 'reading') {
    return (
      <output className="banner info mb" data-testid="both-changed-reading">
        Comparing your edits with version {newer.number}…
      </output>
    );
  }
  if (asked.state === 'failed') {
    return (
      <div className="banner warn mb" role="alert" tabIndex={-1} ref={takeLostFocus}>
        <div className="grow">
          Version {newer.number} could not be read to compare it with your edits, so nothing was put
          on it. {asked.words}
        </div>
        <button
          type="button"
          className="btn sm"
          onClick={() => {
            setAsked({ state: 'reading' });
            compareWith(latest, alive, setAsked);
          }}
        >
          <RefreshCw size={13} /> Try again
        </button>
      </div>
    );
  }
  const { places } = asked;
  const left = places.filter((p) => kept[p.place] === undefined).length;
  const put = (): void => {
    if (left > 0) return;
    putOn.takeTheirs(places.filter((p) => kept[p.place] === 'theirs').map((p) => p.place));
    onPut();
  };
  return (
    <section
      className="card mb"
      data-testid="both-changed"
      aria-labelledby="both-changed-title"
      tabIndex={-1}
      ref={takeLostFocus}
    >
      <div className="card-h">
        <AlertTriangle size={15} color="var(--warn-solid)" />
        <b id="both-changed-title">
          Version {newer.number} also changed {plural(places.length, 'place')} you edited
        </b>
      </div>
      <div className="card-b col" style={{ gap: 12 }}>
        <div className="small">
          Choose what each should hold. Nothing is put on version {newer.number} until you have
          chosen for every one.
        </div>
        {places.map((p) => (
          <fieldset key={p.place} className="col" style={{ gap: 4 }}>
            <legend className="bold">
              {p.name} <span className="muted small">(was {shown(p.was)})</span>
            </legend>
            <label className="row">
              <input
                type="radio"
                name={`both-${p.place}`}
                checked={kept[p.place] === 'yours'}
                onChange={() => setKept((was) => ({ ...was, [p.place]: 'yours' }))}
              />
              Keep yours: <span className="mono">{shown(p.yours)}</span>
            </label>
            <label className="row">
              <input
                type="radio"
                name={`both-${p.place}`}
                checked={kept[p.place] === 'theirs'}
                onChange={() => setKept((was) => ({ ...was, [p.place]: 'theirs' }))}
              />
              Use version {newer.number}’s: <span className="mono">{shown(p.theirs)}</span>
            </label>
          </fieldset>
        ))}
        <div className="row">
          <button
            type="button"
            className="btn sm primary"
            aria-disabled={left > 0 || undefined}
            aria-describedby={left > 0 ? 'both-changed-left' : undefined}
            onClick={put}
            data-testid="both-changed-put"
          >
            Put my edits on version {newer.number}
          </button>
          <button type="button" className="btn sm" onClick={onCancel}>
            Not now
          </button>
          {left > 0 ? (
            <span className="small muted" id="both-changed-left">
              {plural(left, 'place')} left to choose
            </span>
          ) : null}
        </div>
      </div>
    </section>
  );
}
