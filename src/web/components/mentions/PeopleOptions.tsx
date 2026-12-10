/**
 * People offered while typing a name (a mention, a reviewer), as the listbox of a combobox: the
 * field keeps the focus, arrow keys move `active`, and a press picks.
 */
import type { ReactElement } from 'react';
import type { User } from '../../../shared/api/records';
import { Avatar } from '../ui';

export function optionId(listId: string, index: number): string {
  return `${listId}-${index}`;
}

export function PeopleOptions({
  id,
  label,
  people,
  active,
  onPick,
}: {
  id: string;
  label: string;
  people: User[];
  active: number;
  onPick: (person: User) => void;
}): ReactElement {
  return (
    // a listbox of rich rows (avatar, name, title), which a native datalist cannot show
    <div
      id={id}
      // oxlint-disable-next-line jsx-a11y/prefer-tag-over-role
      role="listbox"
      aria-label={label}
      className="mention-list"
      hidden={people.length === 0}
    >
      {people.map((person, index) => (
        <div
          key={person.id}
          id={optionId(id, index)}
          // oxlint-disable-next-line jsx-a11y/prefer-tag-over-role -- the options of the listbox above
          role="option"
          aria-selected={index === active}
          // reached with the arrow keys from the field (aria-activedescendant), never by Tab
          tabIndex={-1}
          // a press, not a click: the field keeps the focus (and the offer stays open) until it lands
          onMouseDown={(e) => {
            e.preventDefault();
            onPick(person);
          }}
        >
          <Avatar user={person} size="sm" /> {person.name}
          <span className="muted small"> · {person.title}</span>
        </div>
      ))}
    </div>
  );
}

/** Arrow keys, Enter or Tab and Escape over an open offer; true when the key was used. */
export function offerKey(
  key: string,
  count: number,
  setActive: (move: (at: number) => number) => void,
  pickActive: () => void,
  close: () => void,
): boolean {
  if (count === 0) return false;
  if (key === 'ArrowDown' || key === 'ArrowUp') {
    const step = key === 'ArrowDown' ? 1 : -1;
    setActive((at) => (at + step + count) % count);
  } else if (key === 'Enter' || key === 'Tab') {
    pickActive();
  } else if (key === 'Escape') {
    close();
  } else {
    return false;
  }
  return true;
}
