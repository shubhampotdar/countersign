/**
 * Who is who, for showing names. The session knows only you (and the demo's sample people); each
 * page's data names everyone it mentions (`users`), and a page puts those in reach of every name
 * shown inside it with `KnownPeople`. Someone neither knows (a removed account, say) is shown as
 * such, never as a blank or an id.
 */
import { createContext, useContext, useMemo, type ReactElement, type ReactNode } from 'react';
import type { User, UsersById } from '../shared/api/records';
import { useSession } from './session';

/** The name shown for someone no record on screen names. */
export const UNKNOWN_PERSON = 'Someone no longer here';

/** null outside every KnownPeople: a name shown there has no source, which is a mistake to catch */
const PageUsers = createContext<UsersById | null>(null);

/** Some pages list their people, others give them by id. */
function isList(users: UsersById | readonly User[] | undefined): users is readonly User[] {
  return Array.isArray(users);
}

/** Puts the people a page's data names in reach of the names shown inside it. */
export function KnownPeople({
  users,
  children,
}: {
  users: UsersById | readonly User[] | undefined;
  children: ReactNode;
}): ReactElement {
  const outer = useContext(PageUsers);
  const known = useMemo((): UsersById => {
    const listed: UsersById = isList(users)
      ? Object.fromEntries(users.map((user) => [user.id, user]))
      : (users ?? {});
    return { ...outer, ...listed };
  }, [outer, users]);
  return <PageUsers.Provider value={known}>{children}</PageUsers.Provider>;
}

/**
 * Looks a person up by id: the page's records first, then the session. Only inside KnownPeople:
 * a page that shows names must say where they come from, or every name would fall back to the
 * session, which on a real server knows only you.
 */
export function usePeople(): (id: string) => User | undefined {
  const page = useContext(PageUsers);
  if (page === null)
    throw new Error('A name is shown outside KnownPeople: give the page its people');
  const { users } = useSession();
  return useMemo(() => (id: string) => page[id] ?? users[id], [page, users]);
}

/** A name to show for an id, whoever it belongs to. */
export function nameOf(user: User | undefined): string {
  return user?.name ?? UNKNOWN_PERSON;
}
