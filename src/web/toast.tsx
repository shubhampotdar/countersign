/** Short-lived notices in the corner of the screen ("Comment added", or what went wrong). */
import {
  createContext,
  useCallback,
  useContext,
  useRef,
  useState,
  type ReactElement,
  type ReactNode,
} from 'react';
import { AlertCircle, CheckCircle2 } from 'lucide-react';

type ToastKind = 'ok' | 'error' | 'info';
type ShowToast = (kind: ToastKind, text: string) => void;

interface Toast {
  id: number;
  kind: ToastKind;
  text: string;
}

/** Errors stay longer: they usually say what to do next. */
const ERROR_TOAST_MS = 7000;
const TOAST_MS = 4000;

const ToastContext = createContext<ShowToast>(() => undefined);

export function useToast(): ShowToast {
  return useContext(ToastContext);
}

/**
 * `owner`: whose toasts these are. When another person starts using the app, what was said to
 * the last one goes, without drawing the page underneath afresh (which would lose its focus).
 */
export function ToastProvider({
  children,
  owner = '',
}: {
  children: ReactNode;
  owner?: string;
}): ReactElement {
  const [toasts, setToasts] = useState<Toast[]>([]);
  const [shownTo, setShownTo] = useState(owner);
  if (shownTo !== owner) {
    setShownTo(owner);
    setToasts([]);
  }
  const nextId = useRef(0);
  const show = useCallback<ShowToast>((kind, text) => {
    nextId.current += 1;
    const id = nextId.current;
    setToasts((all) => [...all, { id, kind, text }]);
    setTimeout(
      () => setToasts((all) => all.filter((t) => t.id !== id)),
      kind === 'error' ? ERROR_TOAST_MS : TOAST_MS,
    );
  }, []);
  return (
    <ToastContext.Provider value={show}>
      {children}
      <output className="toasts">
        {toasts.map((t) => (
          <div key={t.id} className={`toast ${t.kind}`}>
            {t.kind === 'error' ? <AlertCircle size={17} /> : <CheckCircle2 size={17} />}
            <span>{t.text}</span>
          </div>
        ))}
      </output>
    </ToastContext.Provider>
  );
}
