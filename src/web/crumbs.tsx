/**
 * The breadcrumb trail in the top bar. The shell owns the trail; each page
 * says where it is with `useCrumbs` once its data has loaded.
 */
import {
  createContext,
  useContext,
  useEffect,
  useState,
  type ReactElement,
  type ReactNode,
} from 'react';

export interface Crumb {
  label: string;
  /** omitted for the current page */
  to?: string;
}

interface CrumbsState {
  crumbs: Crumb[];
  setCrumbs: (crumbs: Crumb[]) => void;
}

const CrumbsContext = createContext<CrumbsState | null>(null);

function useCrumbsContext(): CrumbsState {
  const context = useContext(CrumbsContext);
  if (!context) throw new Error('Breadcrumbs are used outside <CrumbsProvider>');
  return context;
}

export function CrumbsProvider({ children }: { children: ReactNode }): ReactElement {
  const [crumbs, setCrumbs] = useState<Crumb[]>([]);
  return <CrumbsContext.Provider value={{ crumbs, setCrumbs }}>{children}</CrumbsContext.Provider>;
}

/** The current trail, for the top bar. */
export function useCrumbTrail(): Crumb[] {
  return useCrumbsContext().crumbs;
}

/** Set the trail for this page; null while the page is still loading what it names. */
export function useCrumbs(crumbs: Crumb[] | null): void {
  const { setCrumbs } = useCrumbsContext();
  // pages build a new array on every render: compare by content so the trail is only set when it changes
  const serialized = crumbs === null ? null : JSON.stringify(crumbs);
  useEffect(() => {
    if (serialized !== null) setCrumbs(JSON.parse(serialized) as Crumb[]);
  }, [serialized, setCrumbs]);
}
