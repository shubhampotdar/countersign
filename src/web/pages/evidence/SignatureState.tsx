/**
 * Who signed the evidence pack. The pack carries the Ed25519 signature of the installation that
 * made it; the installation publishes its own key's fingerprint (`/instance`). The page says
 * whether the two match, and how to check the downloaded file's signature offline. The browser
 * does not check the signature bytes itself: this page shows the pack as the server sent it now.
 */
import type { ReactElement } from 'react';
import { ShieldAlert, ShieldCheck } from 'lucide-react';
import type { EvidenceSignature } from '../../../shared/api/evidence';
import { useInstance } from '../../identity/IdentityProvider';

export function SignatureState({ signature }: { signature: EvidenceSignature }): ReactElement {
  const ours = useInstance()?.evidenceKey.keyId ?? null;
  const mine = ours === signature.keyId;
  return (
    <div className="ev-signature" data-testid="evidence-signature">
      <span className={mine ? 'ok-text' : 'warn-text'} style={{ display: 'flex', flex: 'none' }}>
        {mine ? <ShieldCheck size={16} aria-hidden /> : <ShieldAlert size={16} aria-hidden />}
      </span>
      <div>
        {mine ? (
          <b className="ok-text">Signed by this installation</b>
        ) : (
          <b className="warn-text">Signed with a key that is not this installation’s key</b>
        )}{' '}
        ({signature.algorithm}, key <code className="ev-key">{signature.keyId}</code>).{' '}
        <span className="muted">
          Anyone with the downloaded JSON can check that nothing in it changed since, offline, with{' '}
          <code>countersign verify-evidence</code>.
        </span>
      </div>
    </div>
  );
}
