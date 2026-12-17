/**
 * The merged file as a diff before merging: what merging with the decisions so far would change on
 * Main, or what Main brings to the draft, drawn with the same views as the Changes tab. The merge
 * page otherwise shows only questions and counts; this shows what Main becomes. A workbook comes a
 * sheet at a time (getMergedDiff); the cells or paragraphs a decision wrote are marked as the
 * person's; conflicts not decided yet show Main's value for now, and that is said. Asked for only
 * once opened, and again with each decision (once typing pauses) or when Main or the draft moves;
 * an answer worked out for other decisions, other versions or the other side than the page's is
 * never shown: the page says it is working instead.
 */
import { useEffect, useRef, useState, type ReactElement } from 'react';
import { AlertTriangle, Eye, EyeOff, RefreshCw } from 'lucide-react';
import {
  decisionsToken,
  getMergedDiff,
  type MergedDiff,
} from '../../../shared/api/change-requests';
import { call } from '../../api/call';
import { shownCount } from '../../format';
import { isCancelled, toApiError } from '../../api/client';
import { DocDiffView } from '../../components/doc-diff/DocDiffView';
import { cellKey, parseA1 } from '../../components/sheet-grid/addresses';
import type { DecisionMark } from '../../components/sheet-grid/GridCell';
import { XlsxDiffView } from '../../components/xlsx-diff/XlsxDiffView';
import { plural } from '../../format';
import { T } from '../../../shared/glossary';
import type { Resolutions } from './decisions';
import { PREVIEW_PAUSE_MS } from './useMergePreview';

type Against = 'main' | 'draft';

/** A range a decision wrote may be wide; past this many cells the rest is not outlined. */
const DECIDED_CELLS_MOST = 10_000;

/** The versions the merge page shows: Main's and the draft's newest. */
export interface ShownVersions {
  main: number;
  draft: number;
}

/**
 * What the diff is asked for: which side, which sheet, the decisions (by their token) and the
 * versions. A new object each time it is to be asked, so Try again asks again with the same.
 * `now`: asked at once; a change of decisions alone waits for typing to pause.
 */
interface Asked {
  readonly against: Against;
  readonly sheet: string | undefined;
  readonly token: string;
  readonly versions: string;
  readonly now: boolean;
}

type Shown =
  | { state: 'reading' }
  | { state: 'failed'; words: string; status: number }
  | { state: 'shown'; answer: MergedDiff };

/** The cell keys of "B4" or "B4:C9", the first DECIDED_CELLS_MOST of them. */
function keysOf(address: string): string[] {
  const [first, last = first] = address.split(':');
  const from = parseA1(first);
  const to = parseA1(last);
  if (!from || !to) return [];
  const keys: string[] = [];
  for (let r = Math.min(from.r, to.r); r <= Math.max(from.r, to.r); r += 1) {
    for (let c = Math.min(from.c, to.c); c <= Math.max(from.c, to.c); c += 1) {
      if (keys.length >= DECIDED_CELLS_MOST) return keys;
      keys.push(cellKey(r, c));
    }
  }
  return keys;
}

function Undecided({ count }: { count: number }): ReactElement | null {
  if (count <= 0) return null;
  return (
    <output className="banner info mb" data-testid="merged-preview-undecided">
      {plural(count, 'conflict')} {count === 1 ? 'is' : 'are'} not decided yet, so{' '}
      {count === 1 ? 'it shows' : 'they show'} {T.main}’s value for now.
    </output>
  );
}

function SheetTabs({
  answer,
  onShow,
}: {
  answer: MergedDiff;
  onShow: (sheet: string) => void;
}): ReactElement | null {
  if (answer.sheets.length < 2) return null;
  return (
    <nav
      className="row wrap mb"
      aria-label="Sheets of the merged file"
      data-testid="merged-preview-sheets"
    >
      {answer.sheets.map((sheet) => (
        <button
          key={sheet.name}
          type="button"
          className={`btn sm${sheet.name === answer.sheet ? ' primary' : ''}`}
          aria-current={sheet.name === answer.sheet ? 'true' : undefined}
          onClick={() => onShow(sheet.name)}
        >
          {sheet.name} ({plural(sheet.changes, 'change')})
        </button>
      ))}
    </nav>
  );
}

type Answered = Exclude<MergedDiff, { kind: 'refused' }>;
type Place = Answered['decided'][number];

/** Where the conflicts sit in the merged file: decided ones over those not decided yet. */
function marksOf<K>(answer: Answered, keys: (place: Place) => K[]): Map<K, DecisionMark> {
  const marks = new Map<K, DecisionMark>();
  for (const place of answer.undecided) for (const key of keys(place)) marks.set(key, 'undecided');
  for (const place of answer.decided) for (const key of keys(place)) marks.set(key, 'decided');
  return marks;
}

/**
 * What the marks leave out. A conflict decided as Main's wrote nothing over Main, so there is
 * nothing to outline and that is said; for the others, where they landed could not be worked out.
 */
function Unplaced({
  answer,
  where,
  resolutions,
}: {
  answer: Answered;
  where: string;
  resolutions: Resolutions;
}): ReactElement | null {
  const count = answer.unplacedCount;
  if (count <= 0) return null;
  // only the ids listed can be told apart; any past them count among the others
  const keptMain = answer.unplaced.filter((id) => resolutions[id] === 'main').length;
  const others = count - keptMain;
  return (
    <p className="small" data-testid="merged-preview-unplaced">
      {keptMain > 0
        ? `${plural(keptMain, 'conflict')} ${where} decided as ${T.main}’s ${keptMain === 1 ? 'is' : 'are'} not outlined: ${T.main}’s stays as it was there. `
        : ''}
      {others > 0
        ? `${plural(others, 'conflict')} ${where} ${others === 1 ? 'is' : 'are'} not outlined: where ${others === 1 ? 'it' : 'they'} landed in the merged file could not be worked out. The conflicts above say what each decision does.`
        : ''}
    </p>
  );
}

const MARKS_WORDS =
  'What your decisions wrote is outlined with a dashed line; conflicts not decided yet, showing ' +
  `${T.main}’s for now, with a dotted one.`;

/** Combined paragraphs past those the preview outlines (it outlines the first COMBINED_MARKED). */
function CombinedPast({
  answer,
}: {
  answer: Extract<MergedDiff, { kind: 'docx' }>;
}): ReactElement | null {
  const past = (answer.combinedCount ?? 0) - (answer.combined?.length ?? 0);
  if (past <= 0) return null;
  return (
    <p className="small muted" data-testid="merged-preview-combined-more">
      {past === 1
        ? 'One more paragraph holds both sides’ edits than are outlined here: the merge page lists it.'
        : `${shownCount(past)} more paragraphs hold both sides’ edits than are outlined here: the merge page lists them.`}
    </p>
  );
}

function Compared({
  answer,
  resolutions,
  reveal,
}: {
  answer: MergedDiff;
  resolutions: Resolutions;
  /** a document's paragraph to select and show: a new object each time it is asked for */
  reveal: { block: number } | null;
}): ReactElement {
  if (answer.kind === 'refused') {
    return (
      <div className="banner warn mb" data-testid="merged-preview-refused">
        <AlertTriangle size={16} />
        <span>{answer.refusal.message}</span>
      </div>
    );
  }
  if (answer.kind === 'docx') {
    const marks = marksOf(answer, (place) => (place.block === undefined ? [] : [place.block]));
    // a paragraph combined from both sides, where no decision of the person's marks it
    for (const at of answer.combined ?? []) if (!marks.has(at)) marks.set(at, 'combined');
    return (
      <>
        {marks.size > 0 ? <p className="small muted">{MARKS_WORDS}</p> : null}
        <Unplaced answer={answer} where="in this document" resolutions={resolutions} />
        <CombinedPast answer={answer} />
        <DocDiffView
          diff={answer.diff}
          before={answer.before}
          after={answer.after}
          decisionMarks={marks}
          reveal={reveal}
        />
      </>
    );
  }
  const marks = marksOf(answer, (place) =>
    place.sheet === undefined || place.sheet === answer.sheet
      ? (place.cells ?? []).flatMap(keysOf)
      : [],
  );
  return (
    <>
      <p className="small muted" data-testid="merged-preview-no-trace">
        {marks.size > 0 ? `${MARKS_WORDS} ` : ''}
        What moved a cell, and what it feeds, is not traced in this preview: it holds one sheet of
        the merged file at a time.
      </p>
      <Unplaced answer={answer} where="on this sheet" resolutions={resolutions} />
      <XlsxDiffView
        // a fresh view per sheet and side, so it starts at the sheet's first change
        key={`${answer.against}|${answer.sheet ?? ''}`}
        diff={{ ...answer.diff, notRecalculated: answer.notRecalculated }}
        before={answer.before}
        after={answer.after}
        outputs={answer.outputs}
        decisionMarks={marks}
        traced={false}
      />
    </>
  );
}

export function MergedFilePreview({
  crId,
  versions,
  resolutions,
  show = null,
}: {
  crId: number | string;
  /** the versions the page shows: when Main or the draft moves, the preview is asked again */
  versions: ShownVersions;
  /** the decisions the merge would be made with now */
  resolutions: Resolutions;
  /** a paragraph of a document's merged file to show: opened there, a new object each time */
  show?: { block: number } | null;
}): ReactElement {
  const [open, setOpen] = useState(show !== null);
  const [shownFor, setShownFor] = useState(show);
  const section = useRef<HTMLElement>(null);
  if (show !== shownFor) {
    setShownFor(show);
    if (show) setOpen(true);
  }

  const [shown, setShown] = useState<Shown>({ state: 'reading' });
  // the page draws its decisions afresh each time; asked again only when they change (their token)
  const token = decisionsToken(resolutions);
  const versionsKey = `${versions.main}>${versions.draft}`;
  const [asked, setAsked] = useState<Asked>({
    against: 'main',
    sheet: undefined,
    token,
    versions: versionsKey,
    now: true,
  });
  if (asked.versions !== versionsKey) setAsked({ ...asked, versions: versionsKey, now: true });
  else if (asked.token !== token) setAsked({ ...asked, token, now: false });
  const { against } = asked;
  const decisions = useRef(resolutions);
  useEffect(() => {
    decisions.current = resolutions;
  });
  // opened after decisions changed while shut: asked at once
  const wasOpen = useRef(open);
  useEffect(() => {
    if (!open) return undefined;
    const opening = !wasOpen.current;
    wasOpen.current = open;
    const controller = new AbortController();
    const { sheet } = asked;
    const ask = (): void => {
      call(getMergedDiff, {
        params: { id: crId },
        body: {
          resolutions: decisions.current,
          against: asked.against,
          ...(sheet === undefined ? {} : { sheet }),
        },
        // it works out a merge and compares it, and changes nothing
        onlyAsks: true,
        signal: controller.signal,
      }).then(
        (answer) => setShown({ state: 'shown', answer }),
        (error: unknown) => {
          if (isCancelled(error)) return;
          const failed = toApiError(error);
          // a sheet the comparison no longer has (Main moved): the first sheet with changes instead
          if (failed.status === 404 && sheet !== undefined) {
            setAsked((was) => ({ ...was, sheet: undefined, now: true }));
            return;
          }
          setShown({ state: 'failed', words: failed.message, status: failed.status });
        },
      );
    };
    // the server allows each person a few merged diffs a minute: typing asks once it pauses
    if (asked.now || opening) {
      ask();
      return () => controller.abort();
    }
    const timer = setTimeout(ask, PREVIEW_PAUSE_MS);
    return () => {
      clearTimeout(timer);
      controller.abort();
    };
  }, [open, crId, asked]);
  useEffect(() => {
    if (!open) wasOpen.current = false;
  }, [open]);

  // only an answer for exactly what the page shows: its decisions, its versions, the side and sheet
  const answer = shown.state === 'shown' ? shown.answer : null;
  const current =
    answer &&
    answer.decisions === token &&
    answer.mainVersionId === versions.main &&
    answer.draftVersionId === versions.draft &&
    answer.against === against &&
    (asked.sheet === undefined || answer.sheet === asked.sheet)
      ? answer
      : null;
  const failed = shown.state === 'failed' ? shown : null;
  // the paragraph asked for, once the merged file is drawn with it selected: brought into the
  // page's view (whose scroll padding keeps it clear of the merge footer), once each time asked
  const revealed = useRef<{ block: number } | null>(null);
  useEffect(() => {
    if (!show || revealed.current === show || !current) return;
    const paragraph = section.current?.querySelector('.blk.sel');
    if (!paragraph) return;
    revealed.current = show;
    paragraph.scrollIntoView?.({ block: 'center' });
  });
  return (
    <section
      ref={section}
      className="card mb"
      aria-labelledby="merged-preview-title"
      data-testid="merged-preview"
    >
      <div className="card-b">
        <div className="row wrap">
          <h2 className="h3 grow" id="merged-preview-title">
            The merged file
          </h2>
          <button
            type="button"
            className="btn sm"
            aria-expanded={open}
            data-testid="merged-preview-open"
            onClick={() => setOpen((was) => !was)}
          >
            {open ? <EyeOff size={13} /> : <Eye size={13} />}{' '}
            {open ? 'Hide it' : 'Show it as a diff'}
          </button>
        </div>
        {open ? (
          <div className="col" style={{ gap: 10, marginTop: 10 }}>
            <fieldset className="row wrap plain">
              <legend className="small">Compared with:</legend>
              {(['main', 'draft'] as const).map((side) => (
                <button
                  key={side}
                  type="button"
                  className={`btn sm${against === side ? ' primary' : ''}`}
                  aria-pressed={against === side}
                  onClick={() =>
                    setAsked((was) => ({ ...was, against: side, sheet: undefined, now: true }))
                  }
                >
                  {side === 'main' ? T.main : 'The draft'}
                </button>
              ))}
            </fieldset>
            <p className="small muted">
              {against === 'main'
                ? `What merging changes on ${T.main}, with your decisions so far.`
                : `What ${T.main} brings to this draft, with your decisions so far.`}
            </p>
            {failed ? (
              <div className="banner warn mb" role="alert">
                <AlertTriangle size={16} />
                <div className="grow">The merged file could not be compared. {failed.words}</div>
                <button
                  type="button"
                  className="btn sm"
                  onClick={() => {
                    setShown({ state: 'reading' });
                    setAsked((was) => ({ ...was, now: true }));
                  }}
                >
                  <RefreshCw size={13} /> Try again
                </button>
              </div>
            ) : current ? (
              <>
                <Undecided count={current.unresolved} />
                <SheetTabs
                  answer={current}
                  onShow={(sheet) => setAsked((was) => ({ ...was, sheet, now: true }))}
                />
                <Compared answer={current} resolutions={resolutions} reveal={show} />
              </>
            ) : (
              <output className="small muted" data-testid="merged-preview-reading">
                Working out the merged file with your decisions…
              </output>
            )}
          </div>
        ) : null}
      </div>
    </section>
  );
}
