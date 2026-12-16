/**
 * Who is using the app. On start it asks the server what it is (a fresh install that needs its
 * first administrator, the demo, or a normal instance) and, outside the demo, who is signed in.
 * A 401 from any request while someone is signed in means their session ended mid-work: the
 * page stays as it is and `sessionEnded` asks them to sign in again. The tab is pinned to the
 * person it shows (client.ts): an answer for someone else (another tab signed out and in) stops
 * it, and the page is replaced by a notice saying so. Coming back to the tab, one cheap read
 * finds that out before anything is done.
 */
import {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useMemo,
  useRef,
  useState,
  type ReactElement,
  type ReactNode,
} from 'react';
import { getMe, signOut as signOutEndpoint, type Me } from '../../shared/api/identity';
import { getInstance, type InstanceInfo } from '../../shared/api/instance';
import { call } from '../api/call';
import { forgetKept, keepFor, onSignedOutElsewhere } from '../kept';
import {
  type ApiError,
  announceSignedIn,
  newTab,
  onAnotherPerson,
  onSignedOut,
  type Shown,
  showPerson,
  takeUpAgain,
  toApiError,
  whoIsHereNow,
} from '../api/client';
import type * as ActingPerson from '../demo/acting-person';

type DemoModule = typeof ActingPerson;

/** A person's pages being shown: signed in, or the demo acting as someone. */
type Showing =
  | { status: 'signed-in'; instance: InstanceInfo; me: Me; sessionEnded: boolean }
  /** the demo: no accounts, requests act as one of the sample people */
  | { status: 'demo'; instance: InstanceInfo; actingAs: string };

export type IdentityState =
  | { status: 'loading' }
  | { status: 'failed'; error: ApiError }
  /** a fresh install: only the setup page can be shown */
  | { status: 'setup'; instance: InstanceInfo }
  | {
      status: 'signed-out';
      instance: InstanceInfo;
      /**
       * how it came about: the person signed out (the next person starts afresh), or their
       * session ended and they left the page (signing in again brings them back to it)
       */
      after?: { by: 'sign-out' } | { by: 'session-ended'; person: string };
    }
  | Showing
  /**
   * someone else is signed in in this browser now (`now`, null for nobody or not yet known): this
   * tab was `was`'s, and sends nothing more until `was` is signed in here again, when the page
   * carries on as `back`
   */
  | {
      status: 'another-person';
      instance: InstanceInfo;
      was: Shown;
      now: Shown | null;
      back: Showing;
    };

export interface Identity {
  state: IdentityState;
  /** after setup, sign-in, a password reset or an accepted invitation: `me` is signed in */
  signedIn: (me: Me) => void;
  /**
   * end this browser's session; resolves once the app shows the sign-in page. `ended`: the
   * session had already ended and the person is leaving the page, so what they kept stays theirs
   * and signing in again brings them back to it
   */
  signOut: (opts?: { ended?: boolean }) => Promise<void>;
  /** the demo only: act as another sample person */
  actAs: (id: string) => Promise<void>;
  /** ask the server again after it could not be reached */
  retry: () => void;
  /**
   * read the instance's settings and who you are again, in place: after a change to your own
   * role, or a refusal (403) of something the page offered, so the controls follow what changed
   */
  refresh: () => Promise<void>;
}

const IdentityContext = createContext<Identity | null>(null);

/** The instance's settings, for the parts that only need its limits (a page without them has none). */
export const InstanceContext = createContext<InstanceInfo | null>(null);

export function useInstance(): InstanceInfo | null {
  return useContext(InstanceContext);
}

/** The identity where there is one: parts also shown outside the app (tests, the compare page). */
export function useOptionalIdentity(): Identity | null {
  return useContext(IdentityContext);
}

export function useIdentity(): Identity {
  const identity = useContext(IdentityContext);
  if (!identity) throw new Error('useIdentity() is used outside <IdentityProvider>');
  return identity;
}

/** What the app is and who is signed in, from the server. */
async function startingState(): Promise<{ state: IdentityState; demo: DemoModule | null }> {
  const instance = await call(getInstance);
  if (instance.setupRequired) return { state: { status: 'setup', instance }, demo: null };
  if (instance.demo) {
    // the demo's code is loaded only when the server runs the demo (D9)
    const demo = await import('../demo/acting-person');
    const acting = await demo.startActing();
    showPerson(acting);
    return { state: { status: 'demo', instance, actingAs: acting.id }, demo };
  }
  try {
    const me = await call(getMe);
    showPerson(me);
    return { state: { status: 'signed-in', instance, me, sessionEnded: false }, demo: null };
  } catch (e) {
    const error = toApiError(e);
    if (error.reason !== 'signed-out') throw error;
    return { state: { status: 'signed-out', instance }, demo: null };
  }
}

export function IdentityProvider({ children }: { children: ReactNode }): ReactElement {
  const [state, setState] = useState<IdentityState>({ status: 'loading' });
  const demo = useRef<DemoModule | null>(null);
  const mounted = useRef(true);

  const start = useCallback(() => {
    newTab();
    startingState()
      .then((started) => {
        if (!mounted.current) return;
        demo.current = started.demo;
        setState(started.state);
      })
      .catch((e: unknown) => {
        if (mounted.current) setState({ status: 'failed', error: toApiError(e) });
      });
  }, []);

  useEffect(() => {
    mounted.current = true;
    start();
    return () => {
      mounted.current = false;
    };
  }, [start]);

  useEffect(
    () =>
      onSignedOut(() =>
        setState((was) =>
          was.status === 'signed-in' && !was.sessionEnded ? { ...was, sessionEnded: true } : was,
        ),
      ),
    [],
  );

  // the person signed out in another tab: this tab has forgotten what it kept for them (kept.ts),
  // and shows sign-in rather than their page, which may hold work no one else should see
  useEffect(
    () =>
      onSignedOutElsewhere((person) => {
        setState((was) => {
          if (was.status !== 'signed-in' || was.me.id !== person) return was;
          showPerson(null);
          return { status: 'signed-out', instance: was.instance, after: { by: 'sign-out' } };
        });
      }),
    [],
  );

  // another person found signed in: the page gives way to a notice, naming them once known
  useEffect(
    () =>
      onAnotherPerson(({ was }) => {
        setState((before) =>
          before.status === 'signed-in' || before.status === 'demo'
            ? { status: 'another-person', instance: before.instance, was, now: null, back: before }
            : before,
        );
        void whoIsHereNow().then((now) => {
          if (!mounted.current || !now) return;
          setState((before) => (before.status === 'another-person' ? { ...before, now } : before));
        });
      }),
    [],
  );

  // a tab left behind, shown again: who is signed in now; the tab's own person again, and the page
  // carries on as it was (with what was typed, which may be held in this page only)
  const leftBehind = state.status === 'another-person';
  useEffect(() => {
    if (!leftBehind) return;
    const check = (): void => {
      if (document.visibilityState !== 'visible') return;
      void whoIsHereNow().then((now) => {
        if (!mounted.current) return;
        setState((before) => {
          if (before.status !== 'another-person') return before;
          if (now?.id !== before.was.id) return { ...before, now };
          takeUpAgain();
          return before.back;
        });
      });
    };
    document.addEventListener('visibilitychange', check);
    window.addEventListener('focus', check);
    return () => {
      document.removeEventListener('visibilitychange', check);
      window.removeEventListener('focus', check);
    };
  }, [leftBehind]);

  // coming back to the tab: one cheap read, whose answer says who is signed in now
  const showing = state.status === 'signed-in' || state.status === 'demo';
  useEffect(() => {
    if (!showing) return;
    const check = (): void => {
      if (document.visibilityState === 'visible') call(getMe).catch(() => undefined);
    };
    document.addEventListener('visibilitychange', check);
    return () => document.removeEventListener('visibilitychange', check);
  }, [showing]);

  const signedIn = useCallback((me: Me) => {
    showPerson(me);
    announceSignedIn();
    setState((was) =>
      'instance' in was
        ? {
            status: 'signed-in',
            instance: { ...was.instance, setupRequired: false },
            me,
            sessionEnded: false,
          }
        : was,
    );
  }, []);

  const signOut = useCallback(
    async ({ ended = false }: { ended?: boolean } = {}) => {
      // the session ends on the server even if this browser cannot hear back; show sign-in anyway
      await call(signOutEndpoint).catch(() => undefined);
      // signing out takes what the person kept in this browser with them; a session that merely
      // ended keeps it for them (it is theirs alone, read only while they are signed in)
      if (state.status === 'signed-in' && !ended) forgetKept(state.me.id);
      keepFor(null);
      showPerson(null);
      setState((was) =>
        was.status === 'signed-in'
          ? {
              status: 'signed-out',
              instance: was.instance,
              after: ended ? { by: 'session-ended', person: was.me.id } : { by: 'sign-out' },
            }
          : was,
      );
    },
    [state],
  );

  const actAs = useCallback(
    async (id: string) => {
      if (state.status !== 'demo' || !demo.current) return;
      // nobody while the person changes: the answer to the switch is for the new one
      showPerson(null);
      showPerson(await demo.current.actAs(id));
      setState((was) => (was.status === 'demo' ? { ...was, actingAs: id } : was));
    },
    [state],
  );

  const retry = useCallback(() => {
    setState({ status: 'loading' });
    start();
  }, [start]);

  const refresh = useCallback(async () => {
    const [instance, me] = await Promise.all([
      call(getInstance),
      state.status === 'signed-in' ? call(getMe) : Promise.resolve(null),
    ]);
    if (!mounted.current) return;
    setState((was) => {
      if (was.status === 'signed-in') return { ...was, instance, me: me ?? was.me };
      return 'instance' in was ? { ...was, instance } : was;
    });
  }, [state.status]);

  const identity = useMemo(
    (): Identity => ({ state, signedIn, signOut, actAs, retry, refresh }),
    [state, signedIn, signOut, actAs, retry, refresh],
  );
  return (
    <IdentityContext.Provider value={identity}>
      <InstanceContext.Provider value={'instance' in state ? state.instance : null}>
        {children}
      </InstanceContext.Provider>
    </IdentityContext.Provider>
  );
}
