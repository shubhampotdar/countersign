/** The button at the right of the top bar: who is using the app, opening their menu. */
import type { ReactElement, Ref } from 'react';
import { ChevronDown } from 'lucide-react';
import type { User } from '../../shared/api/records';
import { Avatar } from '../components/ui';

export function PersonButton({
  ref,
  person,
  open,
  onToggle,
  menuId,
  testId,
}: {
  ref: Ref<HTMLButtonElement>;
  person: User | null;
  open: boolean;
  onToggle: () => void;
  menuId: string;
  testId: string;
}): ReactElement {
  return (
    <button
      ref={ref}
      type="button"
      className="user-btn"
      onClick={onToggle}
      aria-expanded={open}
      aria-controls={menuId}
      data-testid={testId}
    >
      <Avatar user={person} />
      <span className="who">
        <span>{person?.name ?? '…'}</span>
        <small>{person ? [person.title, person.team].filter(Boolean).join(' · ') : ''}</small>
      </span>
      <ChevronDown size={15} />
    </button>
  );
}
