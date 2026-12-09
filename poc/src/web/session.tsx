/**
 * Who is acting, and what every page needs to know about the demo (its users
 * and workspaces), loaded once from /bootstrap and shared through context.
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
import type { Bootstrap, User, UsersById } from '../shared/api-types';
import { api, getUser, setUser } from './api';

interface Session {
  boot: Bootstrap | null;
  me: User | null;
  userId: string;
  users: UsersById;
  switchUser: (id: string) => void;
  /** load /bootstrap again, after something it summarises changed (a file was added) */
  refreshBoot: () => void;
}

const SessionContext = createContext<Session | null>(null);

export function useSession(): Session {
  const session = useContext(SessionContext);
  if (!session) throw new Error('useSession() is used outside <SessionProvider>');
  return session;
}

export function SessionProvider({ children }: { children: ReactNode }): ReactElement {
  const [boot, setBoot] = useState<Bootstrap | null>(null);
  const [userId, setUserId] = useState(getUser);
  const refreshBoot = useCallback(() => {
    // without bootstrap data pages show their loading state, which is the right fallback
    api<Bootstrap>('/bootstrap')
      .then(setBoot)
      .catch(() => undefined);
  }, []);
  useEffect(refreshBoot, [refreshBoot]);
  const switchUser = useCallback((id: string) => {
    setUser(id);
    setUserId(id);
  }, []);
  const session = useMemo((): Session => {
    const users: UsersById = Object.fromEntries((boot?.users ?? []).map((u) => [u.id, u]));
    return { boot, me: users[userId] ?? null, userId, users, switchUser, refreshBoot };
  }, [boot, userId, switchUser, refreshBoot]);
  return <SessionContext.Provider value={session}>{children}</SessionContext.Provider>;
}
