/**
 * Resolving conflicts: Main changed after the draft started and some of the
 * same cells or paragraphs changed on both sides. Each conflict is decided
 * here (keep one side, or type the final value); the preview of the merged
 * outputs updates with every decision, and Complete merge applies them.
 */
import { useEffect, useState, type ReactElement } from 'react';
import { Link, useNavigate, useParams } from 'react-router-dom';
import {
  AlertTriangle,
  ArrowLeft,
  Check,
  CheckCircle2,
  GitMerge,
  Grid3x3,
  Info,
  Pilcrow,
} from 'lucide-react';
import type { ConflictVersion, MergeConflict, Segment } from '../../engine/browser';
import type { ChangeRequestPageData, MergePreview, VersionView } from '../../shared/api-types';
import { T } from '../../shared/glossary';
import { api, errorMessage, useApi } from '../api';
import { Segs } from '../components/doc-diff/text';
import { ImpactPanel, changeLink } from '../components/Impact';
import { InteractionNotice } from '../components/Interactions';
import { ErrorBox, Loading } from '../components/ui';
import { useCrumbs } from '../crumbs';
import { CUSTOM_CHOICE_PREFIX, conflictPlace, plural } from '../format';
import { useToast } from '../toast';

/** Conflict id → 'main' | 'branch' | 'base' | an option key | 'custom:<typed value>'. */
type Resolutions = Readonly<Record<string, string>>;

const KIND_TITLE: Record<MergeConflict['kind'], string> = {
  cell: 'Both sides changed this cell',
  'row-delete-edit': 'Row deleted on one side, edited on the other',
  'col-delete-edit': 'Column deleted on one side, edited on the other',
  'sheet-delete-edit': 'Sheet deleted on one side, edited on the other',
  'sheet-rename': 'Sheet renamed differently on both sides',
  'sheet-add-add': 'Both sides added a sheet with the same name',
  paragraph: 'Both sides changed this paragraph',
  'paragraph-delete-edit': 'Paragraph deleted on one side, edited on the other',
};

/** A typed value counts as a decision once something is typed. */
function isDecided(choice: string | undefined): boolean {
  if (choice === undefined) return false;
  return !choice.startsWith(CUSTOM_CHOICE_PREFIX) || choice.length > CUSTOM_CHOICE_PREFIX.length;
}

/** " (12 cells from Main, 3 cells from the draft, 2 rows inserted)", or nothing when there are no stats. */
function combinedText(stats: MergePreview['stats'], isDoc: boolean): string {
  if (Object.keys(stats).length === 0) return '';
  const unit = isDoc ? 'paragraph' : 'cell';
  const fromMain = plural(stats.fromMain ?? 0, unit);
  const fromDraft = plural(stats.fromBranch ?? 0, unit);
  const rows =
    !isDoc && stats.rowsInserted ? `, ${plural(stats.rowsInserted, 'row')} inserted` : '';
  return ` (${fromMain} from ${T.main}, ${fromDraft} from the draft${rows})`;
}

export function MergePage(): ReactElement {
  const { id } = useParams();
  const navigate = useNavigate();
  const toast = useToast();
  const { data: page, error } = useApi<ChangeRequestPageData>(`/change-requests/${id}`);
  const [resolutions, setResolutions] = useState<Resolutions>({});
  const [customText, setCustomText] = useState<Readonly<Record<string, string>>>({});
  const [preview, setPreview] = useState<MergePreview | null>(null);
  const [busy, setBusy] = useState(false);
  useCrumbs(
    page
      ? [
          { label: page.workspace.name, to: `/w/${page.workspace.id}` },
          { label: `${T.changeRequest} #${page.cr.number}`, to: `/cr/${page.cr.id}` },
          { label: 'Resolve conflicts' },
        ]
      : null,
  );

  // preview the merge with the decisions so far; a newer decision cancels the request in flight
  useEffect(() => {
    const controller = new AbortController();
    api<MergePreview>(`/change-requests/${id}/merge-preview`, {
      body: { resolutions },
      signal: controller.signal,
    })
      .then(setPreview)
      .catch((e: unknown) => {
        if (!controller.signal.aborted) toast('error', errorMessage(e));
      });
    return () => controller.abort();
  }, [id, resolutions, toast]);

  if (error) {
    return (
      <div className="page">
        <ErrorBox error={error} />
      </div>
    );
  }
  if (!page || !preview) {
    return (
      <div className="page">
        <Loading label="Combining changes…" />
      </div>
    );
  }
  const { conflicts } = preview;
  const decided = conflicts.filter((c) => isDecided(resolutions[c.id])).length;
  const allDecided = decided === conflicts.length;
  // conflicts are what this page is for; anything else that blocks the merge is shown beside the button
  const otherBlockers = preview.blockers.filter((b) => !/conflict/i.test(b));
  const isDoc = page.file.kind === 'docx';

  const choose = (conflictId: string, choice: string): void =>
    setResolutions((current) =>
      current[conflictId] === choice ? current : { ...current, [conflictId]: choice },
    );
  const typeCustom = (conflictId: string, text: string): void => {
    setCustomText((current) => ({ ...current, [conflictId]: text }));
    choose(conflictId, `${CUSTOM_CHOICE_PREFIX}${text}`);
  };
  const merge = async (): Promise<void> => {
    setBusy(true);
    try {
      const version = await api<VersionView>(`/change-requests/${id}/merge`, {
        body: { resolutions },
      });
      toast('ok', `Merged into ${T.main} as version ${version.number}`);
      navigate(`/cr/${id}`);
    } catch (e) {
      toast('error', errorMessage(e));
      setBusy(false);
    }
  };

  if (page.cr.status !== 'open') {
    return (
      <div className="page">
        <div className="banner info">
          <Info size={16} /> This change request is {page.cr.status}.{' '}
          <Link to={`/cr/${id}`}>Back</Link>
        </div>
      </div>
    );
  }
  let footerNote = '';
  if (otherBlockers.length) footerNote = otherBlockers.join(' ');
  else if (allDecided)
    footerNote = `Merging creates a new version of ${T.main} and closes the request.`;
  return (
    <div className="page" style={{ maxWidth: 1100 }}>
      <div className="ph">
        <div className="grow">
          <h1>Resolve conflicts</h1>
          <div className="sub">
            <Link to={`/cr/${id}`}>
              <ArrowLeft size={13} /> #{page.cr.number} {page.cr.title}
            </Link>
          </div>
        </div>
      </div>
      <div className="banner info mb">
        <Info size={16} />
        <div>
          {T.main} changed after this draft started. Everything that does not clash has been
          combined automatically
          {combinedText(preview.stats, isDoc)}. For each item below, choose which version to keep,
          or type the final value.
        </div>
      </div>
      {preview.impact ? (
        <div className="mb">
          <ImpactPanel
            impact={preview.impact}
            rule={preview.rule}
            title={
              allDecided
                ? 'Outputs after merging with these decisions'
                : 'What this does to the outputs'
            }
            testId="merge-impact"
            linkFor={changeLink(Number(id))}
          />
        </div>
      ) : null}
      <InteractionNotice data={preview.interactions} />
      {preview.writer?.writer === 'rebuild' ? (
        <div className="notice mb" data-testid="rebuild-notice">
          <AlertTriangle size={16} />{' '}
          <div>
            <b>The merged file will be rebuilt, not patched.</b> {preview.writer.notices.join(' ')}
          </div>
        </div>
      ) : null}
      {conflicts.length === 0 ? (
        <div className="banner ok mb">
          <CheckCircle2 size={16} /> No conflicts: this can be merged directly.
        </div>
      ) : null}
      {conflicts.map((conflict, index) => (
        <ConflictCard
          key={conflict.id}
          conflict={conflict}
          number={index + 1}
          choice={resolutions[conflict.id]}
          customText={customText[conflict.id] ?? ''}
          onChoose={(choice) => choose(conflict.id, choice)}
          onCustom={(text) => typeCustom(conflict.id, text)}
        />
      ))}
      <div
        className="card"
        style={{ position: 'sticky', bottom: 12, boxShadow: 'var(--shadow-lg)' }}
      >
        <div className="card-b row">
          {allDecided ? (
            <CheckCircle2 size={18} color="var(--ok)" />
          ) : (
            <AlertTriangle size={18} color="#d4a72c" />
          )}
          <b data-testid="decided-count">
            {decided} of {conflicts.length} decided
          </b>
          <span className="grow small muted">{footerNote}</span>
          <button
            type="button"
            className="btn merge lg"
            disabled={busy || !allDecided || otherBlockers.length > 0}
            onClick={merge}
            data-testid="complete-merge"
          >
            <GitMerge size={16} /> {busy ? 'Merging…' : 'Complete merge'}
          </button>
        </div>
      </div>
    </div>
  );
}

function isSegment(value: unknown): value is Segment {
  if (typeof value !== 'object' || value === null) return false;
  const { op, text } = value as Record<string, unknown>;
  return (op === 'eq' || op === 'ins' || op === 'del') && typeof text === 'string';
}

/** A paragraph's word changes, which the server sends as JSON in `detail`. */
function parseSegments(detail: string | undefined): Segment[] | null {
  if (!detail) return null;
  try {
    const parsed: unknown = JSON.parse(detail);
    return Array.isArray(parsed) && parsed.every(isSegment) ? parsed : null;
  } catch {
    return null;
  }
}

/** A formula that points at something the other side deleted. */
const DANGLING_REFERENCE_PREFIX = 'ref|';

interface Side {
  key: 'base' | 'main' | 'branch';
  who: string;
  version: ConflictVersion | undefined;
}

function SideOption({
  side,
  isPara,
  selectable,
  chosen,
  onChoose,
}: {
  side: Side;
  isPara: boolean;
  selectable: boolean;
  chosen: boolean;
  onChoose: () => void;
}): ReactElement {
  const { version } = side;
  const segments = parseSegments(version?.detail);
  return (
    <button
      type="button"
      className={`cf-opt ${selectable ? '' : 'disabled'} ${chosen ? 'chosen' : ''}`}
      onClick={() => {
        if (selectable) onChoose();
      }}
      data-testid={`choose-${side.key}`}
    >
      <span className="who">
        <span>
          {side.who}
          {version?.address && !isPara ? ` · ${version.address}` : ''}
        </span>
        {chosen ? <Check size={14} /> : null}
      </span>
      {isPara ? (
        <span className="t">{segments ? <Segs segs={segments} /> : version?.text}</span>
      ) : (
        <>
          <span className="v">{version?.text ?? '—'}</span>
          {version?.formula ? <span className="f">{version.formula}</span> : null}
        </>
      )}
    </button>
  );
}

function CustomValue({
  conflict,
  isPara,
  isCustom,
  text,
  onCustom,
}: {
  conflict: MergeConflict;
  isPara: boolean;
  isCustom: boolean;
  text: string;
  onCustom: (text: string) => void;
}): ReactElement {
  const borderColor = isCustom ? 'var(--brand-2)' : undefined;
  const mainText = conflict.main?.text;
  return (
    <label className="row" style={{ alignItems: isPara ? 'flex-start' : 'center' }}>
      <span className="small muted nowrap">Or type the final {isPara ? 'wording' : 'value'}:</span>
      {isPara ? (
        <textarea
          className="textarea"
          style={isCustom ? { borderColor } : undefined}
          value={text}
          placeholder={mainText}
          onFocus={() => {
            // start from Main's wording, which is usually closest to the final text
            if (!text && mainText) onCustom(mainText);
          }}
          onChange={(e) => onCustom(e.target.value)}
          data-testid="custom-input"
        />
      ) : (
        <input
          className="input"
          style={{ maxWidth: 320, borderColor }}
          value={text}
          placeholder="e.g. 6.15% or =B5*B11"
          onChange={(e) => onCustom(e.target.value)}
          data-testid="custom-input"
        />
      )}
    </label>
  );
}

function ConflictCard({
  conflict,
  number,
  choice,
  customText,
  onChoose,
  onCustom,
}: {
  conflict: MergeConflict;
  number: number;
  choice: string | undefined;
  customText: string;
  onChoose: (choice: string) => void;
  onCustom: (text: string) => void;
}): ReactElement {
  const isPara = conflict.kind.startsWith('paragraph');
  const isDangling = conflict.id.startsWith(DANGLING_REFERENCE_PREFIX);
  // pick a side by clicking it; other conflicts offer named options instead
  const threeWay =
    (conflict.kind === 'cell' && !isDangling) ||
    conflict.kind === 'paragraph' ||
    conflict.kind === 'sheet-rename';
  const sides: Side[] = [
    { key: 'base', who: 'Starting point', version: conflict.base },
    { key: 'main', who: `${T.main} (now)`, version: conflict.main },
    { key: 'branch', who: 'This draft', version: conflict.branch },
  ];
  const isCustom = choice?.startsWith(CUSTOM_CHOICE_PREFIX) ?? false;
  return (
    <div className={`card conflict ${choice ? 'decided' : ''}`} data-testid="conflict">
      <div className="card-h">
        <span className="tag warn">{number}</span>
        {isPara ? <Pilcrow size={15} /> : <Grid3x3 size={15} />}
        <div className="grow">
          <b>
            {isDangling
              ? 'Formula points at something the other side deleted'
              : KIND_TITLE[conflict.kind]}
          </b>
          <div className="small muted">
            {conflictPlace(conflict)}
            {conflict.label ? ` · ${conflict.label}` : ''}
          </div>
        </div>
        {choice ? (
          <span className="tag ok">
            <Check size={11} /> decided
          </span>
        ) : null}
      </div>
      <div className="card-b col" style={{ gap: 12 }}>
        <div className="small">{conflict.description}</div>
        <div className="cf-grid" style={isPara ? { gridTemplateColumns: '1fr' } : undefined}>
          {sides.map((side) => (
            <SideOption
              key={side.key}
              side={side}
              isPara={isPara}
              selectable={threeWay && side.version?.exists !== undefined}
              chosen={choice === side.key}
              onChoose={() => onChoose(side.key)}
            />
          ))}
        </div>
        {threeWay ? null : (
          <div className="row" style={{ flexWrap: 'wrap' }}>
            {conflict.options.map((option) => (
              <button
                type="button"
                key={option.key}
                className={`btn ${choice === option.key ? 'primary' : ''}`}
                onClick={() => onChoose(option.key)}
                data-testid={`option-${option.key}`}
              >
                {choice === option.key ? <Check size={14} /> : null} {option.label}
              </button>
            ))}
          </div>
        )}
        {conflict.allowCustom ? (
          <CustomValue
            conflict={conflict}
            isPara={isPara}
            isCustom={isCustom}
            text={customText}
            onCustom={onCustom}
          />
        ) : null}
      </div>
    </div>
  );
}
