/**
 * Catches a part of the app that fails while rendering, so the rest stays usable and the person
 * can go elsewhere. Going elsewhere (a new `resetKey`) clears the failure.
 */
import { Component, type ErrorInfo, type ReactNode } from 'react';
import { ErrorState } from './states';

interface Props {
  /** the page being shown; when it changes, a failure is forgotten */
  resetKey: string;
  children: ReactNode;
  /** shown instead of the failed part; by default, a page saying it could not be shown */
  fallback?: ReactNode;
}

interface State {
  failedOn: string | null;
}

export class ErrorBoundary extends Component<Props, State> {
  override state: State = { failedOn: null };

  static getDerivedStateFromError(): Partial<State> {
    return { failedOn: '' };
  }

  static getDerivedStateFromProps(props: Props, state: State): Partial<State> | null {
    // remember which page failed, then forget the failure once the page is another one
    if (state.failedOn === '') return { failedOn: props.resetKey };
    if (state.failedOn !== null && state.failedOn !== props.resetKey) return { failedOn: null };
    return null;
  }

  override componentDidCatch(error: Error, info: ErrorInfo): void {
    // the browser console is where a developer looks; nothing is sent anywhere
    // oxlint-disable-next-line no-console
    console.error(error, info.componentStack);
  }

  override render(): ReactNode {
    if (this.state.failedOn === null) return this.props.children;
    if (this.props.fallback !== undefined) return this.props.fallback;
    return (
      <div className="page">
        <ErrorState error="This page could not be shown. Reload to try again; if it keeps happening, the details are in the browser console." />
      </div>
    );
  }
}
