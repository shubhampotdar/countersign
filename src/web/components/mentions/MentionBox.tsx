/**
 * A comment box that helps write mentions: typing "@" and at least two letters offers the members
 * of the change request's workspace whose names start so (GET /people?q=&workspace=), and picking one puts `@[name](id)` in the text. Arrow
 * keys move through the offer, Enter or Tab takes one, Escape closes it; the box is a combobox
 * for a screen reader.
 */
import { useId, useState, type ReactElement, type KeyboardEvent } from 'react';
import { mention } from '../../../shared/api/common';
import { listPeople } from '../../../shared/api/members';
import type { User } from '../../../shared/api/records';
import { useApi } from '../../api/hooks';
import { useMentionWorkspace } from './MentionScope';
import { offerKey, optionId, PeopleOptions } from './PeopleOptions';

/** "@" and the letters typed since, just before the caret, at the start or after a space. */
const TYPING_MENTION = /(?:^|\s)@([^\s@[\]()]{2,30})$/;
const SHOWN = 6;

interface Typing {
  /** the letters after "@" */
  query: string;
  /** where the "@" is */
  start: number;
  /** the caret */
  end: number;
}

function typingAt(text: string, caret: number): Typing | null {
  const match = TYPING_MENTION.exec(text.slice(0, caret));
  if (!match) return null;
  return { query: match[1], start: caret - match[1].length - 1, end: caret };
}

export function MentionBox({
  value,
  onChange,
  label,
  placeholder,
  testId,
  minHeight,
}: {
  value: string;
  onChange: (text: string) => void;
  label: string;
  placeholder?: string;
  testId?: string;
  minHeight?: number;
}): ReactElement {
  const listId = useId();
  const [typing, setTyping] = useState<Typing | null>(null);
  const [active, setActive] = useState(0);
  const workspace = useMentionWorkspace();
  const { data } = useApi(
    listPeople,
    typing ? { query: { q: typing.query, workspace: String(workspace) } } : null,
  );
  const offered: User[] = typing ? (data?.items ?? []).slice(0, SHOWN) : [];
  const open = offered.length > 0;

  const pick = (person: User): void => {
    if (!typing) return;
    const written = `${mention(person.name, person.id)} `;
    onChange(value.slice(0, typing.start) + written + value.slice(typing.end));
    setTyping(null);
  };
  const onKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>): void => {
    const used = offerKey(
      e.key,
      offered.length,
      setActive,
      () => pick(offered[Math.min(active, offered.length - 1)]),
      () => setTyping(null),
    );
    if (used) e.preventDefault();
  };
  return (
    <div className="mention-box">
      <textarea
        className="textarea"
        style={minHeight ? { minHeight } : undefined}
        placeholder={placeholder}
        aria-label={label}
        value={value}
        // the WAI-ARIA combobox pattern on a textarea: no native element offers names while typing
        // oxlint-disable-next-line jsx-a11y/prefer-tag-over-role
        role="combobox"
        aria-autocomplete="list"
        aria-expanded={open}
        aria-controls={listId}
        aria-activedescendant={open ? optionId(listId, active) : undefined}
        onChange={(e) => {
          onChange(e.target.value);
          setTyping(typingAt(e.target.value, e.target.selectionStart));
          setActive(0);
        }}
        onKeyDown={onKeyDown}
        onBlur={() => setTyping(null)}
        data-testid={testId}
      />
      <PeopleOptions
        id={listId}
        label="People to mention"
        people={offered}
        active={active}
        onPick={pick}
      />
    </div>
  );
}
