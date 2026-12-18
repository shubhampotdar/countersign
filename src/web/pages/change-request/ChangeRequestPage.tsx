/**
 * A change request: header (title, status, what it merges, review actions),
 * the Conversation and Changes tabs, and the review modal. Each tab, the
 * merge box and the review modal have their own module in this folder.
 */
import { useState, type ReactElement } from 'react';
import { MentionScope } from '../../components/mentions/MentionScope';
import { Link, useParams } from 'react-router-dom';
import { Download, FileCheck2, FileDiff, GitBranch, MessageSquare, Info } from 'lucide-react';
import {
  downloadRedline,
  getChangeRequest,
  type ChangeRequestPageData,
  listThreads,
  listTimeline,
} from '../../../shared/api/change-requests';
import { T } from '../../../shared/glossary';
import { can } from '../../access';
import { RoleNote } from '../../components/RoleNote';
import { useApi } from '../../api/hooks';
import { useRest } from '../../api/useRest';
import { KindChips } from '../../components/Kinds';
import { FileIcon, Person, StatusPill } from '../../components/ui';
import { Notices } from '../../components/Notices';
import { PageState, ReloadFailed } from '../../components/states';
import { MERGE_WORKED_OUT } from './loading-words';
import { useCrumbs } from '../../crumbs';
import { NOT_KNOWN, plural } from '../../format';
import { useSession } from '../../session';
import { ChangesTab } from './ChangesTab';
import { ConversationTab } from './ConversationTab';
import { changeCount } from './counts';
import { APPROVE_HELD, ReviewActions, type NotShown } from './ReviewActions';
import { useAskAgain } from '../../api/useAskAgain';
import { ReviewModal, type ReviewState } from './ReviewModal';
import { download } from '../../api/call';
import { DownloadButton } from '../../components/DownloadButton';
import { KnownPeople } from '../../people';
import { useNewerVersion } from './useNewerVersion';

/**
 * One page per request: going to another request inside the app starts the page afresh, so what
 * it held for the last one (the version its Changes tab showed, which an approval names) is not
 * carried over to the next. The two tabs of one request share it.
 */
export function ChangeRequestPage({ tab }: { tab: 'conversation' | 'changes' }): ReactElement {
  const { id } = useParams();
  return <RequestPage key={id} id={id} tab={tab} />;
}

function RequestPage({
  id,
  tab,
}: {
  id: string | undefined;
  tab: 'conversation' | 'changes';
}): ReactElement {
  const { data, error, reload, askAgain } = useApi(
    getChangeRequest,
    id ? { params: { id } } : null,
  );
  const { userId } = useSession();
  const [reviewing, setReviewing] = useState<ReviewState | null>(null);
  // the draft version whose comparison the Changes tab last showed: what an approval names
  const [shownVersion, setShownVersion] = useState<number | null>(null);
  // why the Changes tab shows no comparison: what Approve says it waits for
  const [trouble, setTrouble] = useState<'paused' | 'failed' | null>(null);
  // a newer version asked for with "Show it": its comparison takes the focus once shown
  const [focusOn, setFocusOn] = useState<number | null>(null);
  const listInput = id ? { params: { id } } : null;
  const timeline = useRest(
    listTimeline,
    listInput,
    data ? { items: data.timeline, nextCursor: data.timelineNextCursor } : null,
  );
  const threads = useRest(
    listThreads,
    listInput,
    data ? { items: data.threads, nextCursor: data.threadsNextCursor } : null,
  );
  useCrumbs(
    data
      ? [
          { label: data.workspace.name, to: `/w/${data.workspace.id}` },
          { label: data.file.name, to: `/f/${data.file.id}` },
          { label: `${T.changeRequest} #${data.cr.number}` },
        ]
      : null,
  );
  // while the merged file is still being checked, Merge is held and the request asked for again
  useAskAgain(data, data?.checkingMergedFile === true, reload);
  // only an open request's draft gets new versions to review
  const newer = useNewerVersion(
    data?.cr.status === 'open' ? data.draft.id : null,
    data?.head.id ?? 0,
  );
  if (!data) return <PageState error={error} onRetry={reload} slowly={MERGE_WORKED_OUT} />;
  const { cr } = data;
  const isAuthor = cr.authorId === userId;
  // on the Changes tab, Approve names only the version whose comparison is on screen
  const notShown: NotShown | null =
    tab === 'changes' && shownVersion !== data.head.id ? (trouble ?? 'comparing') : null;
  // the person looking has approved the version under review: show that instead of offering Approve again
  const myApproval = data.reviewers.find(
    (r) => r.userId === userId && r.state === 'approved' && !r.stale,
  );
  const reviewDone = (): void => {
    setReviewing(null);
    reload();
  };
  return (
    // the people this page's data names, for every name shown on it
    <KnownPeople users={{ ...data.users, ...timeline.users, ...threads.users }}>
      {/* comments here mention the members of this change request's workspace */}
      <MentionScope workspaceId={data.workspace.id}>
        <div className={`page ${tab === 'changes' ? 'wide' : ''}`}>
          <ReloadFailed error={error} onRetry={reload} />
          {/* there before anything is said in it, so a newer version is announced as it arrives (no test
              id: empty, it is not on screen, and what waits for a page looks for the first one) */}
          <div aria-live="polite" className="newer-version-region">
            {newer ? (
              <div className="banner info mb" data-testid="newer-version">
                <Info size={16} />
                <span className="grow">
                  Version {newer.number} of the draft was saved since this page was loaded.
                </span>
                <button
                  type="button"
                  className="btn sm"
                  onClick={() => {
                    setFocusOn(newer.id);
                    reload();
                  }}
                >
                  Show it
                </button>
              </div>
            ) : null}
          </div>
          <div className="ph" style={{ marginBottom: 12 }}>
            <Header data={data} />
            <div className="actions">
              {data.file.kind === 'docx' ? (
                <DownloadButton
                  testId="redline-button"
                  label={`Redline (.docx): ${data.file.name} with these changes tracked`}
                  title="Word document with these changes as tracked changes"
                  get={() =>
                    download(downloadRedline, { params: { id: cr.id } }, `redline-${cr.id}.docx`)
                  }
                >
                  <Download size={15} /> Redline (.docx)
                </DownloadButton>
              ) : null}
              <Link className="btn" to={`/cr/${cr.id}/evidence`} data-testid="evidence-button">
                <FileCheck2 size={15} /> Evidence pack
              </Link>
            </div>
            {cr.status === 'open' && !isAuthor && can(data.access, 'review') ? (
              <ReviewActions myApproval={myApproval} onReview={setReviewing} notShown={notShown} />
            ) : null}
          </div>
          {cr.status === 'open' ? (
            <RoleNote
              access={data.access}
              relevant={['comment', 'review', 'contribute', 'merge']}
            />
          ) : null}
          <nav className="tabs" aria-label="Change request views">
            <Link
              to={`/cr/${cr.id}`}
              className={`tab ${tab === 'conversation' ? 'active' : ''}`}
              aria-current={tab === 'conversation' ? 'page' : undefined}
            >
              <MessageSquare size={15} /> Conversation{' '}
              <span className="count">{data.totals.threads}</span>
            </Link>
            <Link
              to={`/cr/${cr.id}/changes`}
              className={`tab ${tab === 'changes' ? 'active' : ''}`}
              aria-current={tab === 'changes' ? 'page' : undefined}
              data-testid="tab-changes"
            >
              <FileDiff size={15} /> Changes
              <ChangeCount counts={data.counts} summary={data.summary} />
            </Link>
            <span className="grow" />
            <span
              className="small muted ellipsis"
              style={{ alignSelf: 'center', maxWidth: '55%' }}
              title={data.summary}
            >
              {data.summary}
            </span>
          </nav>
          {tab === 'conversation' ? (
            <ConversationTab
              data={data}
              reload={reload}
              askAgain={askAgain}
              isAuthor={isAuthor}
              timeline={timeline}
              threads={threads}
              focusOn={focusOn}
            />
          ) : (
            <>
              {/* what the newest version's file says of itself, before its values are read */}
              <Notices notices={data.head.notices} className="mb" />
              <ChangesTab
                data={data}
                reload={reload}
                onShown={setShownVersion}
                onNotShown={setTrouble}
                focusOn={focusOn}
              />
            </>
          )}
          {reviewing ? (
            <ReviewModal
              crId={cr.id}
              // the version whose comparison is on screen, never one the reviewer has not seen: on
              // the Changes tab none until it is shown, and then nothing is approved; the
              // Conversation tab shows what the newest version does (the server refuses an
              // approval of a version that is not the newest)
              versionId={tab === 'changes' ? shownVersion : data.head.id}
              newest={data.head.id}
              heldWhy={notShown ? APPROVE_HELD[notShown] : undefined}
              initial={reviewing}
              onClose={() => setReviewing(null)}
              onDone={reviewDone}
            />
          ) : null}
        </div>
      </MentionScope>
    </KnownPeople>
  );
}

/**
 * The tab's number: none when the draft could not be compared (there is nothing to count), and
 * "not known" when the answer does not carry the engine's count.
 */
function ChangeCount({
  counts,
  summary,
}: Pick<ChangeRequestPageData, 'counts' | 'summary'>): ReactElement | null {
  if (!counts) return null;
  const count = changeCount(counts, summary);
  return (
    <span className="count" data-testid="changes-count">
      {count === null ? NOT_KNOWN : count.toLocaleString('en-US')}
    </span>
  );
}

function Header({ data }: { data: ChangeRequestPageData }): ReactElement {
  const { cr } = data;
  return (
    <div className="grow" style={{ minWidth: 0 }}>
      <div className="title-row">
        <h1 data-testid="cr-title-h">
          {cr.title} <span className="cr-num">#{cr.number}</span>
        </h1>
      </div>
      <div className="sub">
        <StatusPill status={cr.status} />
        <span>
          <Person id={cr.authorId} withAvatar={false} />{' '}
          {cr.status === 'merged' ? 'merged' : 'wants to merge'}{' '}
          {plural(data.totals.versions, 'version')} from the draft{' '}
          <Link to={`/d/${data.draft.id}`}>
            <GitBranch size={12} /> {data.draft.name}
          </Link>{' '}
          into <span className="tag main">{T.main}</span> of
        </span>
        <Link to={`/f/${data.file.id}`} className="row" style={{ gap: 5 }}>
          <FileIcon kind={data.file.kind} small /> {data.file.name}
        </Link>
      </div>
      <div className="cr-kinds">
        <KindChips kind={data.file.kind} counts={data.counts} testId="cr-kinds" />
      </div>
    </div>
  );
}
