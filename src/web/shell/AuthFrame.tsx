/**
 * The frame of the pages used before signing in: the app's name, then one card in the middle. The
 * same card without the frame stands on a page of the signed-in app, under its own top bar.
 */
import { useEffect, type ReactElement, type ReactNode } from 'react';
import { APP_NAME } from '../../shared/glossary';
import { tabTitle, useCrumbs } from '../crumbs';
import { BrandMark } from './TopBar';

interface CardProps {
  title: string;
  intro?: ReactNode;
  children?: ReactNode;
}

function Card({ title, intro, children }: CardProps): ReactElement {
  return (
    <div className="card auth-card">
      <h1>{title}</h1>
      {intro ? <p className="muted auth-intro">{intro}</p> : null}
      {children}
    </div>
  );
}

export function AuthFrame(props: CardProps): ReactElement {
  const { title } = props;
  useEffect(() => {
    document.title = tabTitle(title);
  }, [title]);
  return (
    <>
      <header className="topbar">
        <span className="brand">
          <BrandMark />
          {APP_NAME}
        </span>
      </header>
      <main className="auth-page">
        <Card {...props} />
      </main>
    </>
  );
}

/** The card alone, for someone signed in: the app's top bar and menus stay above it. */
export function AuthCard(props: CardProps): ReactElement {
  // inside the app the trail titles the tab, as on every other page
  useCrumbs([{ label: props.title }]);
  return (
    <div className="auth-page">
      <Card {...props} />
    </div>
  );
}
