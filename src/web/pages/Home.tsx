/** The home page: the workspaces, the way into Compare, and where to see each kind of change. */
import type { ReactElement } from 'react';
import { Link, useLocation } from 'react-router-dom';
import { ArrowLeftRight, ArrowRight, Briefcase, FileStack, GitPullRequest } from 'lucide-react';
import { listWorkspaces, type Bootstrap, type KindExample } from '../../shared/api/workspaces';
import { APP_NAME, APP_TAGLINE, T } from '../../shared/glossary';
import { DOCX_KINDS, XLSX_KINDS, type KindDef } from '../../shared/kinds';
import { useRest } from '../api/useRest';
import { MoreButton } from '../components/MoreButton';
import { FirstRun } from './FirstRun';
import { PageState } from '../components/states';
import { useCrumbs } from '../crumbs';
import { capitalize } from '../format';
import { useSession } from '../session';
import { NewWorkspaceButton } from './NewWorkspace';

/** The notice a navigation here carried, if any. */
function noticeIn(state: unknown): string | null {
  if (typeof state !== 'object' || state === null || !('notice' in state)) return null;
  return typeof state.notice === 'string' ? state.notice : null;
}

export function HomePage(): ReactElement {
  useCrumbs([]);
  const { boot, bootError, refreshBoot } = useSession();
  const { state } = useLocation();
  // why the person is here and not on the page left open before they signed in (identity/next.ts)
  const notice = noticeIn(state);
  const workspaces = useRest(
    listWorkspaces,
    {},
    boot ? { items: boot.workspaces, nextCursor: boot.workspacesNextCursor } : null,
  );
  if (!boot) return <PageState error={bootError} onRetry={refreshBoot} />;
  return (
    <div className="page">
      <div className="ph">
        <div>
          <h1>{T.workspaces}</h1>
          <div className="sub">{APP_TAGLINE}.</div>
        </div>
        <div className="actions">
          <NewWorkspaceButton />
        </div>
      </div>
      {notice ? (
        <output className="banner info mb" data-testid="home-notice">
          {notice}
        </output>
      ) : null}
      <Link to="/compare" className="card home-compare mb" data-testid="home-compare">
        <span className="file-ic" style={{ background: 'var(--accent)' }}>
          <ArrowLeftRight size={18} />
        </span>
        <div className="grow">
          <h2>Compare two files</h2>
          <div className="muted mt-sm">
            Got two copies of a model or a contract by email? Drop them in and see what changed:
            inputs, formulas, recalculated cells, inserted rows, redlined clauses. No workspace
            needed, nothing stored.
          </div>
        </div>
        <ArrowRight size={18} color="var(--brand-2)" />
      </Link>
      <div className="col" style={{ gap: 14 }}>
        {workspaces.items?.length === 0 && !workspaces.more ? <FirstRun /> : null}
        {(workspaces.items ?? []).map((w) => (
          <Link key={w.id} to={`/w/${w.id}`} className="card ws-card" data-testid="workspace-card">
            <div className="row" style={{ alignItems: 'flex-start' }}>
              <span className="file-ic" style={{ background: 'var(--brand)' }}>
                <Briefcase size={18} />
              </span>
              <div className="grow">
                <h2>{w.name}</h2>
                <div className="muted mt-sm">{w.description}</div>
                <div className="row mt small muted" style={{ gap: 18 }}>
                  <span className="row" style={{ gap: 5 }}>
                    <FileStack size={14} /> {w.files} files
                  </span>
                  <span className="row" style={{ gap: 5 }}>
                    <GitPullRequest size={14} /> {w.openRequests} open change requests
                  </span>
                </div>
              </div>
            </div>
          </Link>
        ))}
        <MoreButton more={workspaces.more} busy={workspaces.loadingMore} error={workspaces.error} />
      </div>
      {boot.examples.length > 0 ? <KindExamples boot={boot} /> : null}
      <div className="card mt">
        <div className="card-b small" style={{ lineHeight: 1.6 }}>
          <b>How {APP_NAME} works.</b> Each file has a <b>{T.main}</b> copy that everyone agrees on.
          Nobody edits {T.main} directly: you <b>start a draft</b>, upload your edited file (or edit
          in the browser), and <b>ask for review</b>. Reviewers see exactly which cells or clauses
          changed, comment, and approve. Approved changes are <b>merged into {T.main}</b>, even if
          someone else changed {T.main} in the meantime; anything that clashes is shown side by side
          for a decision.
        </div>
      </div>
      <div className="footer-note">
        Storage: {boot.storage} · Checks: {boot.runner} · Everything runs locally; no data leaves
        this machine. <Link to="/about">About this server</Link>
      </div>
    </div>
  );
}

function KindExamples({ boot }: { boot: Bootstrap }): ReactElement {
  return (
    <div className="card mt" data-testid="kind-examples">
      <div className="card-h">
        <h3>Where to see each kind of change</h3>
        <span className="small muted">one click to a change request that shows it</span>
      </div>
      <div className="card-b examples">
        {[...XLSX_KINDS, ...DOCX_KINDS].map((kind) => {
          const example = boot.examples.find((e) => e.kind === kind.key);
          if (!example) return null;
          const workspace = boot.workspaces.find((w) => w.id === example.workspaceId);
          return (
            <ExampleLink
              key={kind.key}
              kind={kind}
              example={example}
              workspaceName={workspace?.name}
            />
          );
        })}
      </div>
    </div>
  );
}

function ExampleLink({
  kind,
  example,
  workspaceName,
}: {
  kind: KindDef;
  example: KindExample;
  workspaceName: string | undefined;
}): ReactElement {
  return (
    <Link
      to={`/cr/${example.crId}/changes`}
      className="example"
      data-kind={kind.key}
      data-testid="kind-example"
    >
      <i className={`swatch ${kind.tone}`} style={{ marginTop: 3 }} />
      <span style={{ minWidth: 0 }}>
        <b>{capitalize(kind.many)}</b>
        <span className="ex-title">
          #{example.number} {example.title}
          {workspaceName ? ` · ${workspaceName}` : ''}
          {example.status === 'merged' ? ' (merged)' : ''}
        </span>
      </span>
    </Link>
  );
}
