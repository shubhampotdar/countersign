/**
 * How far a returned copy's version stamp can be trusted, in words beside an icon. A verified stamp
 * was signed by this installation and nobody changed it since. One that could not be checked is
 * still used, but may have been edited by hand. A stamp from another file is ignored, and the copy
 * is matched by its content instead.
 */
import type { ReactElement } from 'react';
import { ShieldAlert, ShieldCheck, ShieldOff, ShieldQuestion } from 'lucide-react';
import type { PlacedCopy } from '../../shared/api/files';

const ICON = 16;

export function StampState({ placed }: { placed: PlacedCopy }): ReactElement {
  let icon = <ShieldOff size={ICON} aria-hidden />;
  let title = 'No stamp';
  let detail = 'The file carries no version stamp, so its version was worked out from its content.';
  let tone = 'muted';
  if (placed.stamp?.verified) {
    icon = <ShieldCheck size={ICON} aria-hidden />;
    title = 'Stamp verified';
    detail = 'Signed by this installation when the copy was downloaded, and unchanged since.';
    tone = 'ok-text';
  } else if (placed.stamp) {
    icon = <ShieldAlert size={ICON} aria-hidden />;
    title = 'Stamp not verified';
    detail =
      'Its stamp could not be checked: it was changed by hand or made before stamps were signed. It was used to find the version, but check the changes before asking for review.';
    tone = 'warn-text';
  } else if (placed.foreignStamp) {
    icon = <ShieldQuestion size={ICON} aria-hidden />;
    title = 'Stamp from another file';
    detail = `It carries the stamp of “${placed.foreignStamp.fileName}” (${placed.foreignStamp.label}), which was ignored.`;
    tone = 'warn-text';
  }
  return (
    <div
      className="row small"
      style={{ gap: 6, alignItems: 'flex-start' }}
      data-testid="stamp-state"
    >
      <span className={tone} style={{ display: 'flex', flex: 'none', marginTop: 1 }}>
        {icon}
      </span>
      <span>
        <b className={tone}>{title}.</b> {detail}
      </span>
    </div>
  );
}
