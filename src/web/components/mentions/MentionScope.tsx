/**
 * Whose members a comment may mention: the workspace of the change request being discussed.
 * A comment box offers only them, so a mention reaches someone who can read what it is about.
 */
import { createContext, useContext, type ReactElement, type ReactNode } from 'react';

const Scope = createContext<number | null>(null);

export function MentionScope({
  workspaceId,
  children,
}: {
  workspaceId: number;
  children: ReactNode;
}): ReactElement {
  return <Scope.Provider value={workspaceId}>{children}</Scope.Provider>;
}

/** The workspace whose members a comment box offers; only inside MentionScope. */
export function useMentionWorkspace(): number {
  const workspaceId = useContext(Scope);
  if (workspaceId === null) throw new Error('A comment box is shown outside MentionScope');
  return workspaceId;
}
