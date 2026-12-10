/**
 * A link or token the server shows once (an invitation link, a password reset link, a new API
 * token), in a box to copy from, with what to do with it. It is not kept anywhere after the page
 * moves on.
 */
import { useState, type ReactElement } from 'react';
import { Copy } from 'lucide-react';

export function OneTimeSecret({
  label,
  value,
  note,
}: {
  /** what it is, as the box's accessible name: "Invitation link" */
  label: string;
  value: string;
  /** what to do with it, in a sentence */
  note: string;
}): ReactElement {
  const [copied, setCopied] = useState(false);
  const copy = (): void => {
    void navigator.clipboard?.writeText(value).then(() => setCopied(true));
  };
  return (
    <div className="banner ok col" style={{ alignItems: 'stretch' }} data-testid="one-time-secret">
      <div className="small">{note}</div>
      <div className="row">
        <input
          className="input grow mono"
          aria-label={label}
          value={value}
          readOnly
          onFocus={(e) => e.currentTarget.select()}
        />
        <button type="button" className="btn sm" onClick={copy}>
          <Copy size={13} /> {copied ? 'Copied' : 'Copy'}
        </button>
      </div>
    </div>
  );
}
