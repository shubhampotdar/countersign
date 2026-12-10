/** One conflict to decide: what each side holds, the choices, and typing the final value. */
import type { ReactElement } from 'react';
import { Check, Grid3x3, Pilcrow } from 'lucide-react';
import type { MergeConflict } from '../../../engine/browser';
import { T } from '../../../shared/glossary';
import { CUSTOM_CHOICE_PREFIX, conflictPlace } from '../../format';
import { DANGLING_REFERENCE_PREFIX, SideOption, type Side } from './SideOption';

const KIND_TITLE: Record<MergeConflict['kind'], string> = {
  cell: 'Both sides changed this cell',
  'row-delete-edit': 'Row deleted on one side, edited on the other',
  'col-delete-edit': 'Column deleted on one side, edited on the other',
  'sheet-delete-edit': 'Sheet deleted on one side, edited on the other',
  'sheet-rename': 'Sheet renamed differently on both sides',
  'sheet-add-add': 'Both sides added a sheet with the same name',
  paragraph: 'Both sides changed this paragraph',
  'paragraph-delete-edit': 'Paragraph deleted on one side, edited on the other',
  'row-replace': 'Both sides replaced these rows with different ones',
  'col-replace': 'Both sides replaced these columns with different ones',
  'paragraph-replace': 'Both sides replaced these paragraphs with different ones',
  // a name, note, rule, header or the like: the conflict's own description says which
  item: 'Both sides changed this differently',
};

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

export function ConflictCard({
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
                aria-pressed={choice === option.key}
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
