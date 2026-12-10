/**
 * What every page of a signed-in person needs: who they are, and the people and workspaces they
 * can see, loaded once from /bootstrap and shared through context.
 */
import {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useMemo,
  useState,
  type ReactElement,
  type ReactNode,
} from 'react';
import type { User, UsersById } from '../shared/api/records';
import { getBootstrap, type Bootstrap } from '../shared/api/workspaces';
import { call } from './api/call';
import { keepFor } from './kept';
import { type ApiError, onMaybeChanged, toApiError } from './api/client';

interface Session {
  boot: Bootstrap | null;
  /** why /bootstrap could not be loaded, for the pages that cannot show anything without it */
  bootError: ApiError | null;
  me: User | null;
  userId: string;
  users: UsersById;
  /** load /bootstrap again, after something it summarises changed (a file was added) */
  refreshBoot: () => void;
}

const SessionContext = createContext<Session | null>(null);

export function useSession(): Session {
  const session = useContext(SessionContext);
  if (!session) throw new Error('useSession() is used outside <SessionProvider>');
  return session;
}

/** Whether someone is using the app (signed in, or acting in the demo), so it has pages to offer. */
export function useHasSession(): boolean {
  return useContext(SessionContext) !== null;
}

export function SessionProvider({
  userId,
  account,
  children,
}: {
  userId: string;
  /** the signed-in account; null in the demo, where `userId` is one of the sample people */
  account: User | null;
  children: ReactNode;
}): ReactElement {
  // what is kept in the browser from here on is this person's (the provider is keyed by person)
  useState(() => keepFor(userId));
  const [boot, setBoot] = useState<Bootstrap | null>(null);
  const [bootError, setBootError] = useState<ApiError | null>(null);
  const refreshBoot = useCallback(() => {
    call(getBootstrap)
      .then((loaded) => {
        setBoot(loaded);
        setBootError(null);
      })
      .catch((e: unknown) => {
        setBootError(toApiError(e));
      });
  }, []);
  // what a person can see depends on who they are
  useEffect(refreshBoot, [refreshBoot, userId]);
  // a change that ran out of time may have added a workspace or a file the summary counts
  useEffect(() => onMaybeChanged(refreshBoot), [refreshBoot]);
  const session = useMemo((): Session => {
    const users: UsersById = Object.fromEntries((boot?.users ?? []).map((u) => [u.id, u]));
    const me = users[userId] ?? account;
    return { boot, bootError, me, userId, users, refreshBoot };
  }, [boot, bootError, userId, account, refreshBoot]);
  return <SessionContext.Provider value={session}>{children}</SessionContext.Provider>;
}
