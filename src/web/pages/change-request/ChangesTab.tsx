/**
 * The Changes tab: the diff of the draft against its starting point, with
 * comments on cells and paragraphs. A link can point at a place with
 * ?sheet=&r=&c= (or &addr=, and &side=old for something deleted) or ?block=.
 */
import { useEffect, useMemo, useRef, useState, type ReactElement } from 'react';
import { KnownPeople } from '../../people';
import { useSearchParams } from 'react-router-dom';
import {
  getChangeRequestDiff,
  listThreads,
  type ChangeRequestPageData,
} from '../../../shared/api/change-requests';
import { can } from '../../access';
import { useApi } from '../../api/hooks';
import { useRowKeyChoice } from '../../components/xlsx-diff/useRowKeyChoice';
import { getFile } from '../../../shared/api/files';
import { useRest } from '../../api/useRest';
import { MoreButton } from '../../components/MoreButton';
import { DocDiffView } from '../../components/doc-diff/DocDiffView';
import { ImpactPanel, changeLink } from '../../components/Impact';
import { parseA1 } from '../../components/sheet-grid/addresses';
import { ErrorState, Loading } from '../../components/states';
import { PausedRetry } from '../../components/PausedRetry';
import type { Place } from '../../components/xlsx-diff/items';
import { XlsxDiffView } from '../../components/xlsx-diff/XlsxDiffView';
import { mayAskAgain } from './merge-box/conditions';

/** The cell a link points at: ?sheet= with r and c, or an A1 address (which wins); null without a sheet. */
export function focusFromParams(params: URLSearchParams): Required<Place> | null {
  const sheet = params.get('sheet');
  if (!sheet) return null;
  let r = Number(params.get('r'));
  let c = Number(params.get('c'));
  const cell = parseA1(params.get('addr') ?? '');
  if (cell) ({ r, c } = cell);
  return { sheet, r, c, side: params.get('side') === 'old' ? 'old' : 'new' };
}

export function ChangesTab({
  data,
  reload,
  onShown,
  onNotShown,
  focusOn,
}: {
  data: ChangeRequestPageData;
  reload: () => void;
  /** the draft version whose comparison is on screen, each time one is: what an approval names */
  onShown: (versionId: number) => void;
  /** why no comparison can be shown: paused by the server, or failed; null otherwise */
  onNotShown?: (why: 'paused' | 'failed' | null) => void;
  /** a version whose comparison takes the focus once on screen ("Show it" on a newer version) */
  focusOn: number | null;
}): ReactElement {
  const [params] = useSearchParams();
  const crId = data.cr.id;
  const {
    data: diff,
    error,
    loading,
    reload: reloadDiff,
    askAgain,
  } = useApi(getChangeRequestDiff, { params: { id: crId } });
  // the request compares its newest version: when the page loads a newer one, so does this
  const headId = data.head.id;
  const [askedFor, setAskedFor] = useState(headId);
  if (askedFor !== headId) {
    setAskedFor(headId);
    reloadDiff();
  }
  // an older version's comparison is not left on screen under the newer version's header
  const outdated = diff !== null && loading && diff.to.id !== headId;
  const shownId = diff && !outdated ? diff.to.id : null;
  useEffect(() => {
    if (shownId !== null) onShown(shownId);
  }, [shownId, onShown]);
  const trouble = error ? (error.status === 429 ? 'paused' : 'failed') : null;
  useEffect(() => {
    onNotShown?.(trouble);
  }, [trouble, onNotShown]);
  const shown = useRef<HTMLElement>(null);
  useEffect(() => {
    if (focusOn !== null && shownId === focusOn) shown.current?.focus();
  }, [focusOn, shownId]);
  const focus = useMemo(() => focusFromParams(params), [params]);
  // a sheet's key column is the file's, chosen by who may contribute to its workspace, not only
  // by this request's author: the file's own page says who that is
  const { data: file } = useApi(
    getFile,
    diff && diff.kind === 'xlsx' ? { params: { id: diff.from.fileId } } : null,
  );
  const pickRowKey = useRowKeyChoice(file?.file.id, file?.access, reloadDiff);
  const threads = useRest(
    listThreads,
    { params: { id: crId } },
    diff ? { items: diff.threads, nextCursor: diff.threadsNextCursor } : null,
  );
  const moreThreads = (
    <MoreButton
      more={threads.more}
      busy={threads.loadingMore}
      error={threads.error}
      label="Show more comments"
    />
  );
  // a new comment changes both the threads in the diff and the counts on the page
  const refresh = (): void => {
    reloadDiff();
    reload();
  };
  // asked too often: counted down and asked again, never left as a dead end
  if (error?.status === 429) {
    return <PausedRetry error={error} onRetry={reloadDiff} testId="changes-paused" />;
  }
  if (error) return <ErrorState error={error} onRetry={reloadDiff} />;
  if (!diff || outdated) return <Loading label="Comparing versions…" />;
  return (
    <section
      ref={shown}
      tabIndex={-1}
      className="changes-shown"
      data-testid="changes-shown"
      aria-label={`The changes in version ${diff.to.number}`}
    >
      {comparison()}
    </section>
  );

  function comparison(): ReactElement {
    if (!diff) return <Loading label="Comparing versions…" />;
    const canComment = data.cr.status === 'open' && can(data.access, 'comment');
    // the people the comparison and every page of comments name
    const people = { ...diff.users, ...threads.users };
    if (diff.kind === 'refused') {
      // the two versions could not be compared: what stopped it, in place of the comparison
      return (
        <output className="banner warn" data-testid="changes-refused">
          <div>
            {diff.refusal.message} Comments on the request are on its Conversation tab.
            {/* work that stopped may finish if asked again; the others would be refused the same */}
            {mayAskAgain(diff.refusal) ? (
              <>
                {' '}
                <button
                  type="button"
                  className="btn sm"
                  onClick={askAgain}
                  data-testid="changes-ask-again"
                >
                  Ask again
                </button>
              </>
            ) : null}
          </div>
        </output>
      );
    }
    if (diff.kind === 'docx') {
      const block = params.get('block');
      return (
        <KnownPeople users={people}>
          <DocDiffView
            diff={diff.diff}
            before={diff.before}
            after={diff.after}
            threads={threads.items ?? diff.threads}
            crId={crId}
            canComment={canComment}
            onThreadsChanged={refresh}
            initialBlock={block === null ? null : Number(block)}
          />
          {moreThreads}
        </KnownPeople>
      );
    }
    return (
      <KnownPeople users={people}>
        {data.impact ? (
          <div className="mb">
            <ImpactPanel impact={data.impact} rule={data.rule} compact linkFor={changeLink(crId)} />
          </div>
        ) : null}
        <XlsxDiffView
          diff={diff.diff}
          threads={threads.items ?? diff.threads}
          crId={crId}
          canComment={canComment}
          onThreadsChanged={refresh}
          initialFocus={focus}
          outputs={diff.outputs}
          versions={{ before: diff.from.id, after: diff.to.id }}
          // a merged request's comparison keeps the keys its merge went by: nothing to pick there
          onPickRowKey={diff.rowKeysFixed ? undefined : pickRowKey}
        />
        {moreThreads}
      </KnownPeople>
    );
  }
}
