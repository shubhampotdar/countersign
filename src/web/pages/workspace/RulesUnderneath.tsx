/**
 * Beside "Save rules", once the rules changed under the form: the server's words, what changed,
 * that the person's own changes are kept on top, and each rule both changed differently with both
 * values to choose from.
 */
import type { ReactElement } from 'react';
import { AlertTriangle } from 'lucide-react';
import { takeLostFocus } from '../../components/focus-landing';
import { RULE_NAMES, ruleValue, type RulesClash } from './rules-form';

export interface Underneath {
  /** the refusal's words, when a save was refused for it */
  words: string | null;
  /** one sentence per change */
  changes: string[];
}

function clashName(clash: RulesClash): string {
  return clash.rule === 'reporter'
    ? `Whose reports count for “${clash.check}”`
    : RULE_NAMES[clash.rule];
}

export function RulesUnderneath({
  underneath,
  clashes,
  nameOf,
  onChoose,
}: {
  underneath: Underneath | null;
  clashes: RulesClash[];
  nameOf: (id: string) => string;
  onChoose: (clash: RulesClash, keep: 'mine' | 'theirs') => void;
}): ReactElement {
  return (
    <div
      className="banner warn col"
      style={{ gap: 6, alignItems: 'stretch' }}
      role="alert"
      data-testid="rules-changed-underneath"
      tabIndex={-1}
      ref={takeLostFocus}
    >
      <div className="row" style={{ gap: 6 }}>
        <AlertTriangle size={16} />
        <span>
          {underneath?.words ? `${underneath.words} ` : ''}The rules changed since you opened them
          {underneath?.changes.length ? ':' : '.'}
        </span>
      </div>
      {underneath?.changes.length ? (
        <ul style={{ margin: 0 }}>
          {underneath.changes.map((change) => (
            <li key={change}>{change}</li>
          ))}
        </ul>
      ) : null}
      <span>
        Your own changes are kept on top of them
        {clashes.length ? ', except where you both changed the same rule: choose below' : ''}. Check
        the rules, then save again.
      </span>
      {clashes.map((clash) => (
        <div
          key={clash.rule === 'reporter' ? `reporter:${clash.check}` : clash.rule}
          className="row"
          style={{ gap: 8, flexWrap: 'wrap' }}
          data-testid="rules-clash"
        >
          <b className="grow">{clashName(clash)}</b>
          <button type="button" className="btn sm" onClick={() => onChoose(clash, 'mine')}>
            Keep yours: {ruleValue(clash, clash.mine, nameOf)}
          </button>
          <button type="button" className="btn sm" onClick={() => onChoose(clash, 'theirs')}>
            Keep theirs: {ruleValue(clash, clash.theirs, nameOf)}
          </button>
        </div>
      ))}
    </div>
  );
}
