/**
 * Personal API tokens, for scripts: each acts as you, for reading only or for everything you may
 * do. The secret is shown once, when the token is made; the server keeps only its hash.
 */
import { useState, type ReactElement } from 'react';
import {
  CreateTokenBody,
  createToken,
  listTokens,
  revokeToken,
  type ApiToken,
  type TokenScope,
} from '../../../shared/api/tokens';
import { call } from '../../api/call';
import { useAction } from '../../api/hooks';
import { usePages } from '../../api/usePages';
import { ConfirmDialog } from '../../components/ConfirmDialog';
import { OneTimeSecret } from '../../components/OneTimeSecret';
import { ErrorState } from '../../components/states';
import { Time } from '../../components/ui';
import { FormFailure, TextField } from '../../identity/fields';
import { useCheckedForm } from '../../identity/form';
import { useToast } from '../../toast';
import { useFocusAfterRemoval } from '../../components/useFocusAfterRemoval';
import { MoreButton } from '../../components/MoreButton';
import { BusyButton } from '../../components/BusyButton';

const SCOPE_WORDS: Record<TokenScope, string> = {
  read: 'Read only',
  write: 'Read and change',
};

/** How long a new token lasts, in days; "never" for one that does not expire. */
const LIFETIMES = { '30': '30 days', '90': '90 days', '365': 'A year', never: 'Never' } as const;
type Lifetime = keyof typeof LIFETIMES;
const DAY_MS = 24 * 60 * 60 * 1000;

function expiryOf(lifetime: Lifetime): string | null {
  return lifetime === 'never'
    ? null
    : new Date(Date.now() + Number(lifetime) * DAY_MS).toISOString();
}

export function TokensSection(): ReactElement {
  const toast = useToast();
  const tokens = usePages(listTokens, {});
  const [name, setName] = useState('');
  const [scope, setScope] = useState<TokenScope>('read');
  const [lifetime, setLifetime] = useState<Lifetime>('90');
  const [secret, setSecret] = useState<string | null>(null);
  const [revoking, setRevoking] = useState<ApiToken | null>(null);
  const revoke = useAction({ inDialog: true });

  const form = useCheckedForm(
    CreateTokenBody,
    { name, scope, expiresAt: expiryOf(lifetime) },
    async (body) => {
      const made = await call(createToken, { body });
      setSecret(made.secret);
      setName('');
      tokens.reload();
    },
  );
  const { headingRef, removed } = useFocusAfterRemoval<HTMLHeadingElement>();
  const confirmRevoke = (token: ApiToken): Promise<boolean> =>
    revoke.run(async () => {
      await call(revokeToken, { params: { id: token.id } });
      setRevoking(null);
      toast('ok', `${token.name} revoked: it no longer works`);
      removed();
      tokens.reload();
    });

  return (
    <div>
      <form
        className="card-b col"
        style={{ gap: 12, maxWidth: 560 }}
        onSubmit={form.onSubmit}
        noValidate
      >
        <div className="row" style={{ alignItems: 'flex-end', flexWrap: 'wrap' }}>
          <div className="grow">
            <TextField
              label="Name"
              testId="token-name"
              value={name}
              onChange={setName}
              error={form.errors.name}
              autoComplete="off"
              hint="What it is for, so you can tell it apart later."
            />
          </div>
          <label className="field">
            Access
            <select
              className="select"
              value={scope}
              onChange={(e) => setScope(e.target.value === 'write' ? 'write' : 'read')}
            >
              <option value="read">{SCOPE_WORDS.read}</option>
              <option value="write">{SCOPE_WORDS.write}</option>
            </select>
          </label>
          <label className="field">
            Expires
            <select
              className="select"
              value={lifetime}
              onChange={(e) => {
                const chosen = Object.keys(LIFETIMES).find(
                  (key): key is Lifetime => key === e.target.value,
                );
                if (chosen) setLifetime(chosen);
              }}
            >
              {Object.entries(LIFETIMES).map(([value, words]) => (
                <option key={value} value={value}>
                  {words}
                </option>
              ))}
            </select>
          </label>
          <BusyButton type="submit" className="btn primary" busy={form.busy} failed={form.failed}>
            {form.busy ? 'Making…' : 'Make token'}
          </BusyButton>
        </div>
        <FormFailure failure={form.failure} />
        {secret ? (
          <OneTimeSecret
            label="New API token"
            value={secret}
            note="Copy this token now: it is shown only once. Send it as “Authorization: Bearer <token>”. It acts as you, never with more access than you have."
          />
        ) : null}
      </form>
      {tokens.error && !tokens.items ? (
        <div className="card-b">
          <ErrorState error={tokens.error} onRetry={tokens.reload} />
        </div>
      ) : null}
      <div className="card-h">
        <h3 className="grow" ref={headingRef} tabIndex={-1}>
          Your API tokens
        </h3>
      </div>
      <div className="list" data-testid="tokens">
        {tokens.items?.length === 0 ? (
          <div className="list-item small muted">No API tokens.</div>
        ) : null}
        {tokens.items?.map((token) => (
          <div className="list-item" key={token.id}>
            <div className="grow" style={{ minWidth: 0 }}>
              <div className="bold">{token.name}</div>
              <div className="small muted">
                {SCOPE_WORDS[token.scope]} · made <Time iso={token.createdAt} /> ·{' '}
                {token.lastUsedAt ? (
                  <>
                    last used <Time iso={token.lastUsedAt} />
                  </>
                ) : (
                  'never used'
                )}{' '}
                ·{' '}
                {token.expiresAt ? (
                  <>
                    expires <Time iso={token.expiresAt} />
                  </>
                ) : (
                  'does not expire'
                )}
              </div>
            </div>
            <button
              type="button"
              className="btn sm ghost"
              aria-label={`Revoke ${token.name}`}
              onClick={() => setRevoking(token)}
            >
              Revoke
            </button>
          </div>
        ))}
        <MoreButton more={tokens.more} busy={tokens.loadingMore} />
      </div>
      {revoking ? (
        <ConfirmDialog
          title={`Revoke ${revoking.name}?`}
          confirmLabel="Revoke"
          busy={revoke.busy}
          failed={revoke.failed}
          failure={revoke.failure}
          onConfirm={() => void confirmRevoke(revoking)}
          onCancel={() => setRevoking(null)}
        >
          Anything still using it stops working at once. This cannot be undone.
        </ConfirmDialog>
      ) : null}
    </div>
  );
}
