import { createContext, useCallback, useContext, useEffect, useState, type ReactNode } from 'react';
import { AlertCircle, CheckCircle2, FileSpreadsheet, FileText, GitMerge, Loader2, X, CircleDot, CircleSlash } from 'lucide-react';
import { api, getUser, setUser as persistUser } from '../api';

// ------------------------------------------------------------------ session

export interface User { id: string; name: string; title: string; team: string; initials: string; color: string }
export interface Bootstrap { app: string; users: User[]; workspaces: any[]; storage: string; runner: string }

interface Session {
  boot: Bootstrap | null;
  me: User | null;
  userId: string;
  users: Record<string, User>;
  switchUser: (id: string) => void;
  refreshBoot: () => void;
}
const SessionCtx = createContext<Session>(null as unknown as Session);
export const useSession = () => useContext(SessionCtx);

export function SessionProvider({ children }: { children: ReactNode }) {
  const [boot, setBoot] = useState<Bootstrap | null>(null);
  const [userId, setUserId] = useState(getUser());
  const refreshBoot = useCallback(() => { api<Bootstrap>('/bootstrap').then(setBoot).catch(() => undefined); }, []);
  useEffect(refreshBoot, [refreshBoot]);
  const users = Object.fromEntries((boot?.users ?? []).map((u) => [u.id, u]));
  const switchUser = (id: string) => { persistUser(id); setUserId(id); };
  return (
    <SessionCtx.Provider value={{ boot, me: users[userId] ?? null, userId, users, switchUser, refreshBoot }}>
      {children}
    </SessionCtx.Provider>
  );
}

// ------------------------------------------------------------------ toasts

interface Toast { id: number; kind: 'ok' | 'error' | 'info'; text: string }
const ToastCtx = createContext<(kind: Toast['kind'], text: string) => void>(() => undefined);
export const useToast = () => useContext(ToastCtx);

export function ToastProvider({ children }: { children: ReactNode }) {
  const [toasts, setToasts] = useState<Toast[]>([]);
  const push = useCallback((kind: Toast['kind'], text: string) => {
    const id = Date.now() + Math.random();
    setToasts((t) => [...t, { id, kind, text }]);
    setTimeout(() => setToasts((t) => t.filter((x) => x.id !== id)), kind === 'error' ? 7000 : 4000);
  }, []);
  return (
    <ToastCtx.Provider value={push}>
      {children}
      <div className="toasts" role="status">
        {toasts.map((t) => (
          <div key={t.id} className={`toast ${t.kind}`}>
            {t.kind === 'error' ? <AlertCircle size={17} /> : <CheckCircle2 size={17} />}
            <span>{t.text}</span>
          </div>
        ))}
      </div>
    </ToastCtx.Provider>
  );
}

// ------------------------------------------------------------------ small pieces

export function Avatar({ user, size }: { user?: User | null; size?: 'sm' | 'lg' }) {
  if (!user) return <span className={`avatar ${size ?? ''}`} style={{ background: '#9aa3b2' }}>?</span>;
  return <span className={`avatar ${size ?? ''}`} style={{ background: user.color }} title={`${user.name} · ${user.title}`}>{user.initials}</span>;
}

export function Person({ id, withAvatar = true }: { id: string; withAvatar?: boolean }) {
  const { users } = useSession();
  const u = users[id];
  return (
    <span className="row" style={{ gap: 6, display: 'inline-flex' }}>
      {withAvatar && <Avatar user={u} size="sm" />}
      <b>{u?.name ?? id}</b>
    </span>
  );
}

export function relTime(iso: string): string {
  const d = new Date(iso);
  const s = (Date.now() - d.getTime()) / 1000;
  if (s < 45) return 'just now';
  if (s < 3600) return `${Math.round(s / 60)} min ago`;
  if (s < 86400) return `${Math.round(s / 3600)} h ago`;
  if (s < 86400 * 7) { const n = Math.round(s / 86400); return n === 1 ? 'yesterday' : `${n} days ago`; }
  return d.toLocaleDateString(undefined, { month: 'short', day: 'numeric', year: d.getFullYear() === new Date().getFullYear() ? undefined : 'numeric' });
}
export function absTime(iso: string): string {
  return new Date(iso).toLocaleString(undefined, { month: 'short', day: 'numeric', year: 'numeric', hour: 'numeric', minute: '2-digit' });
}
export function Time({ iso }: { iso: string }) {
  return <time dateTime={iso} title={absTime(iso)}>{relTime(iso)}</time>;
}

export function StatusPill({ status }: { status: 'open' | 'merged' | 'closed' }) {
  const ic = status === 'open' ? <CircleDot size={14} /> : status === 'merged' ? <GitMerge size={14} /> : <CircleSlash size={14} />;
  return <span className={`pill ${status}`}>{ic}{status === 'open' ? 'Open' : status === 'merged' ? 'Merged' : 'Closed'}</span>;
}

export function FileIcon({ kind, small }: { kind: 'xlsx' | 'docx'; small?: boolean }) {
  return (
    <span className={`file-ic ${kind} ${small ? 'sm' : ''}`}>
      {kind === 'xlsx' ? <FileSpreadsheet size={small ? 14 : 19} /> : <FileText size={small ? 14 : 19} />}
    </span>
  );
}

export function Loading({ label = 'Loading…' }: { label?: string }) {
  return <div className="empty row" style={{ justifyContent: 'center' }}><Loader2 size={16} className="spin" /> {label}</div>;
}

export function ErrorBox({ error }: { error: string }) {
  return <div className="banner bad"><AlertCircle size={18} /> <div>{error}</div></div>;
}

export function Modal({ title, onClose, children, footer, width }: { title: ReactNode; onClose: () => void; children: ReactNode; footer?: ReactNode; width?: number }) {
  useEffect(() => {
    const h = (e: KeyboardEvent) => { if (e.key === 'Escape') onClose(); };
    window.addEventListener('keydown', h);
    return () => window.removeEventListener('keydown', h);
  }, [onClose]);
  return (
    <div className="modal-bg" onMouseDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="modal" style={width ? { width } : undefined} role="dialog" aria-modal="true">
        <div className="modal-h"><h2 className="grow">{title}</h2><button className="btn ghost sm" onClick={onClose} aria-label="Close"><X size={16} /></button></div>
        <div className="modal-b">{children}</div>
        {footer && <div className="modal-f">{footer}</div>}
      </div>
    </div>
  );
}

export function plural(n: number, one: string, many = `${one}s`) {
  return `${n} ${n === 1 ? one : many}`;
}

export function fmtBytes(n: number) {
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(0)} KB`;
  return `${(n / 1024 / 1024).toFixed(1)} MB`;
}
