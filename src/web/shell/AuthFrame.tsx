/** The frame of the pages used before signing in: the app's name, then one card in the middle. */
import type { ReactElement, ReactNode } from 'react';
import { APP_NAME } from '../../shared/glossary';
import { BrandMark } from './TopBar';

export function AuthFrame({
  title,
  intro,
  children,
}: {
  title: string;
  intro?: ReactNode;
  children?: ReactNode;
}): ReactElement {
  return (
    <>
      <header className="topbar">
        <span className="brand">
          <BrandMark />
          {APP_NAME}
        </span>
      </header>
      <main className="auth-page">
        <div className="card auth-card">
          <h1>{title}</h1>
          {intro ? <p className="muted auth-intro">{intro}</p> : null}
          {children}
        </div>
      </main>
    </>
  );
}
