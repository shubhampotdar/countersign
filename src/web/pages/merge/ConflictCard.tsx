/** One conflict to decide: what each side holds, the choices, and typing the final value. */
import { useId, type ReactElement } from 'react';
import { Check, Grid3x3, Pilcrow } from 'lucide-react';
import type { MergeConflict } from '../../../engine/browser';
import { T } from '../../../shared/glossary';
import { CUSTOM_CHOICE_PREFIX, conflictPlace } from '../../format';
import { ItemConflictRow } from '../../components/item-changes/ItemRow';
import { conflictTitle } from './conflict-kinds';
import { ReplaceSides } from './ReplaceSides';
import { DANGLING_REFERENCE_PREFIX, SideOption, type Side } from './SideOption';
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
}: {
  conflict: MergeConflict;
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
          onFocus={() => {
            // start from Main's wording, which is usually closest to the final text
            if (!text && mainText) onCustom(mainText);
          }}
          onChange={(e) => onCustom(e.target.value)}
          aria-describedby={describedBy}
          aria-invalid={describedBy ? true : undefined}
          data-testid="custom-input"
        />
      ) : (
        <input
          className="input"
          style={{ maxWidth: 320, borderColor }}
          value={text}
          placeholder="e.g. 6.15% or =B5*B11"
          onChange={(e) => onCustom(e.target.value)}
          aria-describedby={describedBy}
          aria-invalid={describedBy ? true : undefined}
          data-testid="custom-input"
        />
      )}
    </label>
  );
}

export function ConflictCard({
  conflict,
  number,
  choice,
  customText,
  onChoose,
  onCustom,
  refusal,
  decideAgain = false,
}: {
  conflict: MergeConflict;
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
  // a typed value decides only while it holds something
  const decided = isDecided(choice);
  const isReplace = REPLACE_KINDS.has(conflict.kind);
  const isItem = conflict.kind === 'item';
  const optionButtons = (
    <div className="row" style={{ flexWrap: 'wrap' }}>
      {conflict.options.map((option) => (
        <button
          type="button"
          key={option.key}
          className={`btn ${choice === option.key ? 'primary' : ''}`}
          aria-pressed={choice === option.key}
          onClick={() => onChoose(option.key)}
          data-testid={`option-${option.key}`}
        >
          {choice === option.key ? <Check size={14} /> : null} {option.label}
        </button>
      ))}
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
          <b>
            {isDangling
              ? 'Formula points at something the other side deleted'
              : conflictTitle(conflict.kind, conflict)}
          </b>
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
      <div className="card-b col" style={{ gap: 12 }}>
        <div className="small">{conflict.description}</div>
        {refusal ? (
          <div className="field-error" role="alert" id={refusalId}>
            {refusal}
          </div>
        ) : null}
        {isReplace ? (
          <ReplaceSides conflict={conflict} choice={choice} onChoose={onChoose} />
        ) : isItem ? (
          <ItemConflictRow
            label={conflict.label ?? 'This item'}
            base={textOf(conflict.base)}
            main={textOf(conflict.main)}
            branch={textOf(conflict.branch)}
            mainLabel={T.main}
          >
            <div className="mt">{optionButtons}</div>
          </ItemConflictRow>
        ) : (
          <>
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
            {threeWay ? null : optionButtons}
          </>
        )}
        {takesTypedValue(conflict) ? (
          <CustomValue
            conflict={conflict}
            isPara={isPara}
            isCustom={isCustom}
            text={customText}
            onCustom={onCustom}
            describedBy={refusal ? refusalId : undefined}
          />
        ) : null}
      </div>
    </div>
  );
}
