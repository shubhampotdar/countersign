/**
 * Labelled fields that name their own mistake, tied to the input for screen readers. A field is
 * required unless marked `optional`, which its label says; the form's schema does the checking,
 * so forms using these set `noValidate` and the browser only announces what is required.
 */
import { useId, useState, type ReactElement, type ReactNode } from 'react';
import type { ApiError } from '../api/client';
import { ErrorState } from '../components/states';

interface TextFieldProps {
  label: string;
  value: string;
  onChange: (value: string) => void;
  error?: string;
  hint?: ReactNode;
  type?: 'text' | 'email' | 'password' | 'url';
  autoComplete: string;
  readOnly?: boolean;
  optional?: boolean;
  /** start here when the page opens */
  first?: boolean;
  testId?: string;
}

export function TextField({
  label,
  value,
  onChange,
  error,
  hint,
  type = 'text',
  autoComplete,
  readOnly,
  optional = false,
  first,
  testId,
}: TextFieldProps): ReactElement {
  const id = useId();
  const hintId = `${id}-hint`;
  const errorId = `${id}-error`;
  const describedBy = [error ? errorId : null, hint ? hintId : null].filter(Boolean).join(' ');
  return (
    <div className="field">
      <label htmlFor={id}>
        {label}
        {optional ? <span className="muted"> (optional)</span> : null}
      </label>
      <input
        id={id}
        className="input"
        type={type}
        value={value}
        onChange={(e) => onChange(e.target.value)}
        autoComplete={autoComplete}
        readOnly={readOnly}
        required={!optional}
        // the one field a page is for, as a sign-in form's address
        // oxlint-disable-next-line jsx-a11y/no-autofocus
        autoFocus={first}
        // the same, inside a dialog, which places the focus itself when it opens
        data-autofocus={first || undefined}
        aria-invalid={error ? true : undefined}
        aria-describedby={describedBy || undefined}
        spellCheck={false}
        data-testid={testId}
      />
      {error ? (
        <span className="field-error" id={errorId}>
          {error}
        </span>
      ) : null}
      {hint ? (
        <span className="hint" id={hintId}>
          {hint}
        </span>
      ) : null}
    </div>
  );
}

/** A password, hidden unless the person chooses to see what they typed. */
export function PasswordField(
  props: Omit<TextFieldProps, 'type'> & { autoComplete: 'current-password' | 'new-password' },
): ReactElement {
  const [shown, setShown] = useState(false);
  return (
    <div className="password-field">
      <TextField {...props} type={shown ? 'text' : 'password'} />
      <label className="toggle small">
        <input type="checkbox" checked={shown} onChange={(e) => setShown(e.target.checked)} /> Show
        password
      </label>
    </div>
  );
}

/** What went wrong with the whole form, with the server's reference to quote. */
export function FormFailure({ failure }: { failure: ApiError | null }): ReactElement | null {
  return failure ? <ErrorState error={failure} /> : null;
}
