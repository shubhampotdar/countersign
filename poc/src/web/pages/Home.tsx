import { Link } from 'react-router-dom';
import { Briefcase, GitPullRequest, FileStack, ArrowLeftRight, ArrowRight } from 'lucide-react';
import { APP_NAME, APP_TAGLINE, T } from '../../shared/glossary';
import { useCrumbs } from '../App';
import { Loading, useSession } from '../components/ui';

export function HomePage() {
  useCrumbs([]);
  const { boot } = useSession();
  if (!boot) return <div className="page"><Loading /></div>;
  return (
    <div className="page">
      <div className="ph">
        <div>
          <h1>{T.workspaces}</h1>
          <div className="sub">{APP_TAGLINE}.</div>
        </div>
      </div>
      <Link to="/compare" className="card home-compare mb" data-testid="home-compare">
        <span className="file-ic" style={{ background: 'var(--accent)' }}><ArrowLeftRight size={18} /></span>
        <div className="grow">
          <h2>Compare two files</h2>
          <div className="muted mt-sm">Got two copies of a model or a contract by email? Drop them in and see what changed: inputs, formulas, recalculated cells, inserted rows, redlined clauses. No workspace needed, nothing stored.</div>
        </div>
        <ArrowRight size={18} color="var(--brand-2)" />
      </Link>
      <div className="col" style={{ gap: 14 }}>
        {boot.workspaces.map((w) => (
          <Link key={w.id} to={`/w/${w.id}`} className="card ws-card" data-testid="workspace-card">
            <div className="row" style={{ alignItems: 'flex-start' }}>
              <span className="file-ic" style={{ background: 'var(--brand)' }}><Briefcase size={18} /></span>
              <div className="grow">
                <h2>{w.name}</h2>
                <div className="muted mt-sm">{w.description}</div>
                <div className="row mt small muted" style={{ gap: 18 }}>
                  <span className="row" style={{ gap: 5 }}><FileStack size={14} /> {w.files} files</span>
                  <span className="row" style={{ gap: 5 }}><GitPullRequest size={14} /> {w.openRequests} open change requests</span>
                </div>
              </div>
            </div>
          </Link>
        ))}
      </div>
      <div className="card mt">
        <div className="card-b small" style={{ lineHeight: 1.6 }}>
          <b>How {APP_NAME} works.</b> Each file has a <b>{T.main}</b> copy that everyone agrees on. Nobody edits {T.main} directly:
          you <b>start a draft</b>, upload your edited file (or edit in the browser), and <b>ask for review</b>.
          Reviewers see exactly which cells or clauses changed, comment, and approve. Approved changes are <b>merged into {T.main}</b>,
          even if someone else changed {T.main} in the meantime; anything that clashes is shown side by side for a decision.
        </div>
      </div>
      <div className="footer-note">Storage: {boot.storage} · Checks: {boot.runner} · Everything runs locally; no data leaves this machine.</div>
    </div>
  );
}
