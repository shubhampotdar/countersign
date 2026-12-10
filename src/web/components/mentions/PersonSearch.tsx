/**
 * A field that finds a person by name (GET /people?q=, from two letters) and hands the one picked
 * to `onPick`, then empties itself for the next. People in `leaveOut` are not offered.
 */
import { useId, useState, type ReactElement } from 'react';
import { listPeople } from '../../../shared/api/members';
import type { User } from '../../../shared/api/records';
import { useApi } from '../../api/hooks';
import { offerKey, optionId, PeopleOptions } from './PeopleOptions';

const SHOWN = 6;

export function PersonSearch({
  label,
  leaveOut,
  onPick,
  disabled,
}: {
  label: string;
  leaveOut: readonly string[];
  onPick: (person: User) => void;
  disabled?: boolean;
}): ReactElement {
  const listId = useId();
  const [text, setText] = useState('');
  const [active, setActive] = useState(0);
  const query = text.trim();
  const { data } = useApi(listPeople, query.length >= 2 ? { query: { q: query } } : null);
  const offered =
    query.length >= 2
      ? (data?.items ?? []).filter((p) => !leaveOut.includes(p.id)).slice(0, SHOWN)
      : [];
  const pick = (person: User): void => {
    setText('');
    onPick(person);
  };
  return (
    <div className="mention-box">
      <input
        className="input"
        aria-label={label}
        placeholder="Find someone by name…"
        value={text}
        disabled={disabled}
        role="combobox"
        aria-autocomplete="list"
        aria-expanded={offered.length > 0}
        aria-controls={listId}
        aria-activedescendant={offered.length ? optionId(listId, active) : undefined}
        onChange={(e) => {
          setText(e.target.value);
          setActive(0);
        }}
        onKeyDown={(e) => {
          const used = offerKey(
            e.key,
            offered.length,
            setActive,
            () => pick(offered[Math.min(active, offered.length - 1)]),
            () => setText(''),
          );
          if (used) e.preventDefault();
        }}
      />
      <PeopleOptions
        id={listId}
        label="People found"
        people={offered}
        active={active}
        onPick={pick}
      />
    </div>
  );
}
