/**
 * The pages around signing in, and which of them a person sees: a fresh install shows only setup,
 * someone signed out sees only these pages (anything else asks them to sign in first), and someone
 * signed in is sent on from the sign-in pages to where they were going.
 */
import { lazy, type ReactElement } from 'react';
import { Navigate, Route, Routes, useLocation } from 'react-router-dom';
import { INVITATION_PATH, PASSWORD_RESET_PATH } from '../shared/api/links';
import { useIdentity } from './identity/IdentityProvider';
import { nextFor, signInFor } from './identity/next';

const SetupPage = lazy(() =>
  import('./pages/identity/SetupPage').then((m) => ({ default: m.SetupPage })),
);
const SignInPage = lazy(() =>
  import('./pages/identity/SignInPage').then((m) => ({ default: m.SignInPage })),
);
const ForgotPasswordPage = lazy(() =>
  import('./pages/identity/ForgotPasswordPage').then((m) => ({ default: m.ForgotPasswordPage })),
);
const ResetPasswordPage = lazy(() =>
  import('./pages/identity/ResetPasswordPage').then((m) => ({ default: m.ResetPasswordPage })),
);
const InvitationPage = lazy(() =>
  import('./pages/identity/InvitationPage').then((m) => ({ default: m.InvitationPage })),
);

function ToSignIn(): ReactElement {
  const { pathname, search } = useLocation();
  const { state } = useIdentity();
  const after = state.status === 'signed-out' ? state.after : undefined;
  // after a sign-out the next person starts afresh: the last person's page is not theirs to open
  if (after?.by === 'sign-out') return <Navigate to="/sign-in" replace />;
  const person = after?.by === 'session-ended' ? after.person : undefined;
  return <Navigate to={signInFor(pathname + search, person)} replace />;
}

function OnToNext(): ReactElement {
  const { search } = useLocation();
  const { state } = useIdentity();
  const me =
    state.status === 'signed-in' ? state.me.id : state.status === 'demo' ? state.actingAs : '';
  // a page left open by someone else is not opened for this person: home, saying why
  const next = nextFor(search, me);
  return <Navigate to={next.path} replace state={next.notice ? { notice: next.notice } : null} />;
}

export function SetupRoutes(): ReactElement {
  return (
    <Routes>
      <Route path="/setup" element={<SetupPage />} />
      <Route path="*" element={<Navigate to="/setup" replace />} />
    </Routes>
  );
}

export function SignedOutRoutes(): ReactElement {
  return (
    <Routes>
      <Route path="/sign-in" element={<SignInPage />} />
      <Route path="/forgot-password" element={<ForgotPasswordPage />} />
      <Route path={PASSWORD_RESET_PATH} element={<ResetPasswordPage />} />
      <Route path={INVITATION_PATH} element={<InvitationPage />} />
      <Route path="*" element={<ToSignIn />} />
    </Routes>
  );
}

/** The sign-in pages for someone signed in; `app` is every other page. */
export function SignedInRoutes({ demo, app }: { demo: boolean; app: ReactElement }): ReactElement {
  return (
    <Routes>
      <Route path="/sign-in" element={<OnToNext />} />
      <Route path="/setup" element={<OnToNext />} />
      <Route path="/forgot-password" element={<OnToNext />} />
      {/* a reset link opened while signed in sets that account's password and signs in as it */}
      <Route path={PASSWORD_RESET_PATH} element={demo ? <OnToNext /> : <ResetPasswordPage />} />
      {/* every other page, the invitation page included, has the app's top bar and its menus */}
      <Route path="*" element={app} />
    </Routes>
  );
}
