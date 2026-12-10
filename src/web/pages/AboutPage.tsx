/**
 * Which server this is: its version, its limits, and the public key its evidence packs are signed
 * with, in full, so someone checking a pack offline can compare the fingerprint by eye.
 */
import type { ReactElement } from 'react';
import { APP_NAME } from '../../shared/glossary';
import { useCrumbs } from '../crumbs';
import { fmtBytes } from '../format';
import { useInstance } from '../identity/IdentityProvider';

export function AboutPage(): ReactElement | null {
  useCrumbs([{ label: 'About' }]);
  const instance = useInstance();
  if (!instance) return null;
  const { evidenceKey } = instance;
  return (
    <div className="page" style={{ maxWidth: 760 }} data-testid="about">
      <div className="ph">
        <div>
          <h1>About {instance.name}</h1>
          <div className="sub">
            {APP_NAME} {instance.version}
            {instance.commit ? ` (${instance.commit.slice(0, 12)})` : ''}
            {instance.demo ? ' · running the demo' : ''}
          </div>
        </div>
      </div>
      <div className="card card-b col gap">
        <dl className="about-facts">
          <dt>Uploads</dt>
          <dd>Takes files up to {fmtBytes(instance.maxUploadBytes)}.</dd>
          <dt>New workspaces</dt>
          <dd>
            {instance.workspaceCreation === 'anyone'
              ? 'Anyone signed in can create one.'
              : 'Only administrators can create one.'}
          </dd>
          <dt>Email</dt>
          <dd>
            {instance.emailEnabled
              ? 'Sends email for invitations and password resets.'
              : 'Sends no email: invitation and reset links are passed on by hand.'}
          </dd>
        </dl>
      </div>
      <div className="card card-b mt">
        <h2>Evidence signing key</h2>
        <p className="small muted mt-sm">
          Every evidence pack from this server is signed with this Ed25519 key. To check a
          downloaded pack offline, run <code>countersign verify-evidence</code> on it with this key;
          the fingerprint in the pack must match the one below.
        </p>
        <div className="small mt">
          <b>Fingerprint</b>
          <div className="mono about-key">{evidenceKey.keyId}</div>
        </div>
        <details className="small mt">
          <summary>Public key (PEM)</summary>
          <pre className="mono about-key">{evidenceKey.publicKey}</pre>
        </details>
      </div>
    </div>
  );
}
