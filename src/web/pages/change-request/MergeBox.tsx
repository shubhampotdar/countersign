/**
 * The merge box at the end of the conversation: for an open request, each
 * condition for merging (reviews, checks, the impact rule, conflicts with
 * Main) and the Merge button; for a merged one, the result and its
 * self-check; for a closed one, Reopen.
 */
import { useState, type ReactElement, type ReactNode } from 'react';
import { Link, useNavigate } from 'react-router-dom';
import {
  AlertTriangle,
  Check,
  Download,
  GitMerge,
  RotateCcw,
  ShieldCheck,
  XCircle,
} from 'lucide-react';
import type {
  ChangeRequestPageData,
  ImpactRule,
  MergeRecord,
  MergeWriter,
  VersionView,
} from '../../../shared/api-types';
import { T } from '../../../shared/glossary';
import { ApiError, api, downloadUrl, errorMessage } from '../../api';
import { InteractionNotice } from '../../components/Interactions';
import { Person, Time } from '../../components/ui';
import { approvalCount, plural } from '../../format';
import { useToast } from '../../toast';

type Reload = () => void;

export function MergeBox({
  data,
  reload,
}: {
  data: ChangeRequestPageData;
  reload: Reload;
}): ReactElement {
  if (data.cr.status === 'merged') return <MergedBox data={data} />;
  if (data.cr.status === 'closed') return <ClosedBox crId={data.cr.id} reload={reload} />;
  return <OpenMergeBox data={data} reload={reload} />;
}

/** One condition of the merge box: a coloured icon, a headline and a line of detail. */
function Condition({
  tone,
  icon,
  title,
  detail,
  testId,
}: {
  tone: 'ok' | 'warn' | 'bad';
  icon: ReactElement;
  title: ReactNode;
  detail: ReactNode;
  testId?: string;
}): ReactElement {
  return (
    <div className="mb-row" data-testid={testId}>
      <span className={`mb-ic ${tone}`}>{icon}</span>
      <div className="grow">
        {title}
        <div className="small muted mt-sm">{detail}</div>
      </div>
    </div>
  );
}

function MergedBox({ data }: { data: ChangeRequestPageData }): ReactElement {
  const { cr, mergedVersion, mergeRecord } = data;
  return (
    <div className="merge-box" data-testid="merge-box">
      <div className="mb-row">
        <span className="mb-ic merged">
          <GitMerge size={16} />
        </span>
        <div className="grow">
          <b>
            Merged into {T.main} as version {mergedVersion?.number}
          </b>
          {cr.merged_by && cr.merged_at ? (
            <div className="small muted mt-sm">
              by <Person id={cr.merged_by} withAvatar={false} /> <Time iso={cr.merged_at} />
            </div>
          ) : null}
        </div>
        {mergedVersion ? (
          <a className="btn sm" href={downloadUrl(mergedVersion.id)}>
            <Download size={13} /> Download merged file
          </a>
        ) : null}
      </div>
      {mergeRecord?.self_check ? (
        <div className="mb-row">
          <VerifiedLine record={mergeRecord} />
        </div>
      ) : null}
    </div>
  );
}

function ClosedBox({ crId, reload }: { crId: number; reload: Reload }): ReactElement {
  const toast = useToast();
  const reopen = async (): Promise<void> => {
    try {
      await api(`/change-requests/${crId}/reopen`, { body: {} });
      reload();
    } catch (e) {
      toast('error', errorMessage(e));
    }
  };
  return (
    <div className="merge-box">
      <div className="mb-row">
        <span className="mb-ic muted">
          <XCircle size={16} />
        </span>
        <div className="grow">
          <b>Closed without merging</b>
        </div>
        <button type="button" className="btn sm" onClick={reopen}>
          <RotateCcw size={13} /> Reopen
        </button>
      </div>
    </div>
  );
}

function ReviewCondition({ data }: { data: ChangeRequestPageData }): ReactElement {
  const approvalsOk = data.approvals >= data.required;
  const requesters = data.reviewers.filter((r) => r.state === 'changes_requested');
  if (requesters.length) {
    return (
      <Condition
        tone="bad"
        icon={<AlertTriangle size={16} />}
        title={<b>Changes requested</b>}
        detail={
          <>
            {requesters.map((r) => (
              <Person key={r.user_id} id={r.user_id} withAvatar={false} />
            ))}{' '}
            asked for changes.
          </>
        }
      />
    );
  }
  return (
    <Condition
      tone={approvalsOk ? 'ok' : 'warn'}
      icon={approvalsOk ? <Check size={16} /> : <AlertTriangle size={16} />}
      title={<b>{approvalsOk ? 'Approved' : 'Review required'}</b>}
      detail={`${approvalCount(data.approvals, data.required)}. The author cannot approve their own request.`}
    />
  );
}

function ChecksCondition({ data }: { data: ChangeRequestPageData }): ReactElement {
  const failing = data.checks.filter((c) => c.status === 'failed').length;
  const checksOk = data.checks.length > 0 && failing === 0;
  return (
    <Condition
      tone={checksOk ? 'ok' : 'bad'}
      icon={checksOk ? <Check size={16} /> : <XCircle size={16} />}
      title={<b>{checksOk ? 'All checks passed' : `${plural(failing, 'check')} failing`}</b>}
      detail="Checks must pass before merging (workspace rule)."
    />
  );
}

function RuleCondition({ rule }: { rule: ImpactRule }): ReactElement {
  const moves = rule.triggered.map((t) => `${t.label} ${t.deltaText}`).join(', ');
  return (
    <Condition
      testId="rule-row"
      tone={rule.satisfied ? 'ok' : 'warn'}
      icon={rule.satisfied ? <Check size={16} /> : <AlertTriangle size={16} />}
      title={
        <b>
          {rule.satisfied
            ? `Signed off by ${rule.approverName}`
            : `Needs sign-off from ${rule.approverName}`}
        </b>
      }
      detail={
        <>
          {moves}. Workspace rule: a move of more than {rule.bps} bps in a key output needs approval
          from {rule.approverName}
          {rule.approverTitle ? ` (${rule.approverTitle})` : ''}, checked again on the final merged
          numbers.
        </>
      }
    />
  );
}

/** Whether Main moved under the draft, and what that means for merging. */
function mainStatus(merge: ChangeRequestPageData['merge']): { title: string; detail: string } {
  const newer = plural(merge.mainVersionsSince, 'newer version');
  if (merge.conflicts) {
    return {
      title: `${plural(merge.conflicts, 'conflict')} with ${T.main} need a decision`,
      detail: `${T.main} changed some of the same cells or paragraphs after this draft started (${newer}). Everything else will be combined automatically.`,
    };
  }
  if (merge.mainMoved) {
    return {
      title: `No conflicts with ${T.main}`,
      detail: `${T.main} has ${newer}; both sets of changes will be combined automatically.`,
    };
  }
  return {
    title: `${T.main} has not changed since this draft started`,
    detail: 'The draft will become the new version of Main as it is.',
  };
}

/** The server refuses a merge that has conflicts and lists them in the error body. */
function hasConflicts(e: unknown): boolean {
  if (!(e instanceof ApiError)) return false;
  const { body } = e;
  return (
    typeof body === 'object' && body !== null && 'conflicts' in body && Boolean(body.conflicts)
  );
}

function OpenMergeBox({
  data,
  reload,
}: {
  data: ChangeRequestPageData;
  reload: Reload;
}): ReactElement {
  const toast = useToast();
  const navigate = useNavigate();
  const [busy, setBusy] = useState(false);
  const { cr, rule, merge: mergeState } = data;
  const conflicts = mergeState.conflicts;
  const otherBlockers = data.blockers.length > 0;
  const status = mainStatus(mergeState);
  const merge = async (): Promise<void> => {
    setBusy(true);
    try {
      const version = await api<VersionView>(`/change-requests/${cr.id}/merge`, {
        body: { resolutions: {} },
      });
      toast('ok', `Merged into ${T.main} as version ${version.number}`);
      reload();
    } catch (e) {
      // Main moved and now conflicts: decide them on the merge page
      if (hasConflicts(e)) navigate(`/cr/${cr.id}/merge`);
      else toast('error', errorMessage(e));
    } finally {
      setBusy(false);
    }
  };
  const close = async (): Promise<void> => {
    try {
      await api(`/change-requests/${cr.id}/close`, { body: {} });
      reload();
    } catch (e) {
      toast('error', errorMessage(e));
    }
  };
  return (
    <div className="merge-box" data-testid="merge-box">
      <ReviewCondition data={data} />
      {data.requireChecks ? <ChecksCondition data={data} /> : null}
      {rule?.applies && rule.triggered.length > 0 ? <RuleCondition rule={rule} /> : null}
      {data.interactions ? (
        <div className="mb-row">
          <span className="mb-ic warn">
            <AlertTriangle size={16} />
          </span>
          <InteractionNotice data={data.interactions} compact />
        </div>
      ) : null}
      {data.writerPlan?.writer === 'rebuild' ? (
        <Condition
          testId="rebuild-notice"
          tone="warn"
          icon={<AlertTriangle size={16} />}
          title={<b>The merged file will be rebuilt, not patched</b>}
          detail={data.writerPlan.notices.join(' ')}
        />
      ) : null}
      <Condition
        tone={conflicts ? 'warn' : 'ok'}
        icon={conflicts ? <AlertTriangle size={16} /> : <Check size={16} />}
        title={<b data-testid="merge-status">{status.title}</b>}
        detail={status.detail}
      />
      <div className="mb-row" style={{ background: 'var(--surface-2)' }}>
        {conflicts ? (
          <Link className="btn merge" to={`/cr/${cr.id}/merge`} data-testid="resolve-conflicts">
            <GitMerge size={15} /> Resolve conflicts{otherBlockers ? '' : ' and merge'}
          </Link>
        ) : (
          <button
            type="button"
            className="btn merge"
            disabled={otherBlockers || busy}
            onClick={merge}
            data-testid="merge-button"
          >
            <GitMerge size={15} /> {busy ? 'Merging…' : T.merge}
          </button>
        )}
        <span className="grow small muted" style={{ alignSelf: 'center' }}>
          {otherBlockers ? data.blockers.join(' ') : ''}
        </span>
        <button type="button" className="btn sm ghost" onClick={close}>
          Close request
        </button>
      </div>
    </div>
  );
}

/** How the merged file was written, said after the verdict. */
const WRITER_NOTE: Record<MergeWriter, string> = {
  patch: 'Written by patching Main’s file: everything not edited is byte-for-byte unchanged.',
  copy: '',
  rebuild: 'The file was rebuilt.',
};

/** The self-check of a merge: what was confirmed present in the merged file, or why it was refused. */
function VerifiedLine({ record }: { record: MergeRecord }): ReactElement | null {
  const check = record.self_check;
  if (!check) return null;
  if (!check.ok) {
    return (
      <div className="notice grow">
        <XCircle size={16} />{' '}
        <div>
          <b>Merge refused by its self-check.</b> {check.residue[0]}
        </div>
      </div>
    );
  }
  const { fromDraft, fromMain, decisions } = check.confirmed;
  const decided = decisions ? `, plus ${plural(decisions, 'recorded decision')}` : '';
  const verdict =
    check.note ??
    `The merged file was re-read and compared with both sides: ${plural(fromDraft, 'change')} from the draft and ${fromMain} from Main are present${decided}, and nothing else differs.`;
  // anything not patched in place or copied as it was counts as rebuilt
  const writerNote = WRITER_NOTE[record.writer ?? 'rebuild'];
  return (
    <div className="verified grow" data-testid="merge-verified">
      <ShieldCheck size={16} style={{ flex: 'none', marginTop: 1 }} />
      <div>
        <b>Merge verified.</b> {verdict} <span className="muted">{writerNote}</span>
        {record.notices.length > 0 ? <div className="mt-sm">{record.notices.join(' ')}</div> : null}
      </div>
    </div>
  );
}
