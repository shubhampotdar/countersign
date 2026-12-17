/**
 * One conflict to decide: what each side holds, the choices, and typing the final value. A
 * conflict the preview cut short (`clipped`) says so, and nothing can be chosen or typed on it
 * until it is shown whole: a decision is never made on part of a value.
 */
import { useId, useLayoutEffect, useRef, useState, type ReactElement } from 'react';
import { Check, Grid3x3, Pilcrow, Scissors } from 'lucide-react';
import type { MergeConflict } from '../../../engine/browser';
import type { ShownConflict } from '../../../shared/api/engine';
import { BusyButton } from '../../components/BusyButton';
import { T } from '../../../shared/glossary';
import { CUSTOM_CHOICE_PREFIX, conflictPlace } from '../../format';
import { ItemConflictRow } from '../../components/item-changes/ItemRow';
import {
  BOTH_MOVED_PREFIX,
  DANGLING_REFERENCE_PREFIX,
  REWRITE_PREFIX,
  mergeConflictTitle,
} from './conflict-kinds';
import { ReplaceSides } from './ReplaceSides';
import { placeText } from './move-place';
import { SideOption, type Side } from './SideOption';
import { OptionLines } from './ReplacedParagraph';
import { REPLACE_KINDS, takesTypedValue } from './typed-value';
import { isDecided } from './decisions';

/** A side's text, or null where that side has no such item. */
function textOf(version: MergeConflict['base']): string | null {
  return version?.exists ? version.text : null;
}

function CustomValue({
  conflict,
  isPara,
  isCustom,
  text,
  onCustom,
  describedBy,
  held,
}: {
  conflict: MergeConflict;
  /** cut short and not yet shown whole: nothing can be typed */
  held: boolean;
  isPara: boolean;
  isCustom: boolean;
  text: string;
  onCustom: (text: string) => void;
  /** the id of why the server would not take this decision */
  describedBy?: string;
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
          readOnly={held}
          onFocus={() => {
            // start from Main's wording, which is usually closest to the final text
            if (!held && !text && mainText) onCustom(mainText);
          }}
          onChange={(e) => onCustom(e.target.value)}
          aria-describedby={describedBy}
          aria-invalid={describedBy ? true : undefined}
          aria-disabled={held || undefined}
          data-testid="custom-input"
        />
      ) : (
        <input
          className="input"
          style={{ maxWidth: 320, borderColor }}
          value={text}
          readOnly={held}
          placeholder="e.g. 6.15% or =B5*B11"
          onChange={(e) => onCustom(e.target.value)}
          aria-describedby={describedBy}
          aria-invalid={describedBy ? true : undefined}
          aria-disabled={held || undefined}
          data-testid="custom-input"
        />
      )}
    </label>
  );
}

/** Said on a conflict cut short, with the way to see it whole. */
function CutShort({
  ask,
  onShowWhole,
  id,
  todo,
}: {
  ask: WholeAsk;
  onShowWhole: () => void;
  id: string;
  /** what there is to do with it once whole, in its kind's terms: "choose or type its final wording" */
  todo: string;
}): ReactElement {
  return (
    <div className="notice" id={id} data-testid="conflict-cut-short">
      <Scissors size={16} aria-hidden />
      <div className="grow">
        Some of this conflict is too long to show here and is cut short (marked “…”). See it whole
        before you {todo}.
        {ask.error ? (
          <div className="field-error" role="alert">
            {ask.error}
          </div>
        ) : null}
      </div>
      <BusyButton
        type="button"
        className="btn sm"
        busy={ask.busy}
        failed={ask.error !== undefined}
        onClick={onShowWhole}
        data-testid="show-whole"
      >
        {ask.busy ? 'Fetching it whole…' : 'Show it whole'}
      </BusyButton>
    </div>
  );
}

/** What the three sides of a conflict are called where it is shown. */
export interface SideNames {
  readonly base: string;
  readonly main: string;
  readonly branch: string;
}

/** A change request's merge: the starting point, Main as it is now, and the draft. */
export const MERGE_SIDES: SideNames = {
  base: 'Starting point',
  main: `${T.main} (now)`,
  branch: 'This draft',
};

/** Fetching a conflict whole: under way, or what went wrong. */
export interface WholeAsk {
  busy: boolean;
  error?: string;
}

export function ConflictCard({
  conflict: shown,
  whole,
  wholeAsk = { busy: false },
  onShowWhole,
  number,
  choice,
  customText,
  onChoose,
  onCustom,
  refusal,
  decideAgain = false,
  sideNames = MERGE_SIDES,
}: {
  /** what its sides are called: a merge's by default; putting edits on a newer version names its own */
  sideNames?: SideNames;
  /** as the preview shows it, perhaps cut short */
  conflict: ShownConflict;
  /** the same conflict whole, once fetched */
  whole?: MergeConflict;
  wholeAsk?: WholeAsk;
  onShowWhole?: () => void;
  /** its decision was dropped because its sides changed when Main moved */
  decideAgain?: boolean;
  /** why the server would not take the decision made, until another is chosen */
  refusal?: string;
  number: number;
  choice: string | undefined;
  customText: string;
  onChoose: (choice: string) => void;
  onCustom: (text: string) => void;
}): ReactElement {
  const refusalId = useId();
  const cutId = useId();
  const conflict = whole ?? shown;
  // cut short and not yet seen whole: what it shows is part of it, so nothing is chosen by it
  const held = shown.clipped === true && whole === undefined;
  const choose = (picked: string): void => {
    if (!held) onChoose(picked);
  };
  // shown whole: the button pressed goes with the notice, so the focus goes to the value shown, in
  // the same commit (a layout effect), so it never falls to the page in between
  const body = useRef<HTMLDivElement>(null);
  const heldBefore = useRef(held);
  // a rewrite's wordings show plain until the person asks for their word changes
  const [showChanges, setShowChanges] = useState(false);
  useLayoutEffect(() => {
    if (heldBefore.current && !held) body.current?.focus();
    heldBefore.current = held;
  }, [held]);
  const isPara = conflict.kind.startsWith('paragraph');
  const isDangling = conflict.id.startsWith(DANGLING_REFERENCE_PREFIX);
  const isRewrite = conflict.id.startsWith(REWRITE_PREFIX);
  // pick a side by clicking it; other conflicts offer named options instead
  // a paragraph both moved is decided by where it goes, which only its options say
  const threeWay =
    (conflict.kind === 'cell' && !isDangling) ||
    (conflict.kind === 'paragraph' && !conflict.id.startsWith(BOTH_MOVED_PREFIX)) ||
    conflict.kind === 'sheet-rename';
  // a side is picked only where the engine offers it (no starting point when it is not an option)
  const offered = new Set(conflict.options.map((option) => option.key));
  const offers = (key: string): boolean => conflict.options.length === 0 || offered.has(key);
  const sides: Side[] = [
    { key: 'base', who: sideNames.base, version: conflict.base },
    { key: 'main', who: sideNames.main, version: conflict.main },
    { key: 'branch', who: sideNames.branch, version: conflict.branch },
  ];
  const isCustom = choice?.startsWith(CUSTOM_CHOICE_PREFIX) ?? false;
  // a typed value decides only while it holds something
  const decided = isDecided(choice);
  const isReplace = REPLACE_KINDS.has(conflict.kind);
  const isItem = conflict.kind === 'item';
  const optionButtons = (
    <div className="row" style={{ flexWrap: 'wrap' }}>
      {conflict.options.map((option) => {
        const place = placeText(option);
        return (
          <button
            type="button"
            key={option.key}
            className={`btn ${choice === option.key ? 'primary' : ''} ${place ? 'cf-placed' : ''}`}
            aria-pressed={choice === option.key}
            aria-disabled={held || undefined}
            aria-describedby={held ? cutId : undefined}
            onClick={() => choose(option.key)}
            data-testid={`option-${option.key}`}
          >
            {choice === option.key ? <Check size={14} /> : null} {option.label}
            {place ? (
              <span className="tiny muted">
                {' · '}
                <span data-testid={`option-place-${option.key}`}>{place}</span>
              </span>
            ) : null}
          </button>
        );
      })}
    </div>
  );
  return (
    <div
      className={`card conflict ${decided ? 'decided' : ''}`}
      data-testid="conflict"
      data-decide-again={decideAgain || undefined}
      // focus lands on the first to decide again after a merge refused because Main moved
      tabIndex={decideAgain ? -1 : undefined}
    >
      <div className="card-h">
        <span className="tag warn">{number}</span>
        {isPara ? <Pilcrow size={15} /> : <Grid3x3 size={15} />}
        <div className="grow">
          <b>{mergeConflictTitle(conflict)}</b>
          <div className="small muted">
            {conflictPlace(conflict)}
            {conflict.label && conflict.label !== conflict.location ? ` · ${conflict.label}` : ''}
          </div>
        </div>
        {decideAgain && !decided ? <span className="tag warn">decide again</span> : null}
        {decided ? (
          <span className="tag ok">
            <Check size={11} /> decided
          </span>
        ) : null}
      </div>
      <div
        className="card-b col"
        style={{ gap: 12 }}
        ref={body}
        tabIndex={-1}
        data-testid="conflict-body"
      >
        <div className="small">{conflict.description}</div>
        {held ? (
          <CutShort
            ask={wholeAsk}
            onShowWhole={() => onShowWhole?.()}
            id={cutId}
            todo={
              takesTypedValue(conflict)
                ? `choose or type its final ${isPara ? 'wording' : 'value'}`
                : 'choose'
            }
          />
        ) : null}
        {refusal ? (
          <div className="field-error" role="alert" id={refusalId}>
            {refusal}
          </div>
        ) : null}
        {isReplace ? (
          <ReplaceSides
            conflict={conflict}
            choice={choice}
            onChoose={choose}
            heldBy={held ? cutId : undefined}
          />
        ) : isItem ? (
          <ItemConflictRow
            label={conflict.label ?? 'This item'}
            base={textOf(conflict.base)}
            main={textOf(conflict.main)}
            branch={textOf(conflict.branch)}
            mainLabel={sideNames === MERGE_SIDES ? T.main : sideNames.main}
          >
            <div className="mt">{optionButtons}</div>
          </ItemConflictRow>
        ) : (
          <>
            {isRewrite ? (
              <div className="row">
                <button
                  type="button"
                  className="btn sm ghost"
                  aria-pressed={showChanges}
                  onClick={() => setShowChanges((was) => !was)}
                >
                  Show changes
                </button>
              </div>
            ) : null}
            <div className="cf-grid" style={isPara ? { gridTemplateColumns: '1fr' } : undefined}>
              {sides.map((side) => (
                <SideOption
                  key={side.key}
                  side={side}
                  isPara={isPara}
                  selectable={
                    !held && threeWay && side.version?.exists !== undefined && offers(side.key)
                  }
                  chosen={choice === side.key}
                  onChoose={() => choose(side.key)}
                  plain={isRewrite && !showChanges}
                />
              ))}
            </div>
            {threeWay ? null : optionButtons}
            {threeWay ? null : <OptionLines conflict={conflict} />}
          </>
        )}
        {takesTypedValue(conflict) ? (
          <CustomValue
            conflict={conflict}
            isPara={isPara}
            isCustom={isCustom}
            text={customText}
            onCustom={onCustom}
            held={held}
            describedBy={
              [refusal ? refusalId : '', held ? cutId : ''].join(' ').trim() || undefined
            }
          />
        ) : null}
      </div>
    </div>
  );
}
