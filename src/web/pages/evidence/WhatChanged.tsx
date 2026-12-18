/** What the request changes: cells, rows, columns and sheets, or paragraphs; and the key outputs. */
import type { ReactElement } from 'react';
import type {
  EvidenceItemChange,
  EvidencePack,
  EvidenceStructuralChange,
} from '../../../shared/api/evidence';
import { kindName, structuralKindKey } from '../../../shared/kinds';
import { itemKindName } from '../../components/item-changes/item-kinds';
import { colLetters } from '../../components/sheet-grid/addresses';
import { plural } from '../../format';
import { TableScroll } from '../../components/TableScroll';
import type { KeyOutputImpact } from './parts';
import { CutMark, CutNote } from './cut';
import { WHY_NOT_USED } from '../../components/xlsx-diff/key-reasons';

/** Defined names, notes, rules, headers and the like, one row each. */
function ItemTable({
  items,
  cut,
}: {
  items: EvidenceItemChange[];
  cut: EvidencePack['cut'];
}): ReactElement | null {
  if (items.length === 0) return null;
  return (
    <>
      <TableScroll label="Items changed">
        <table className="ev-table" data-testid="evidence-items">
          <thead>
            <tr>
              <th>What</th>
              <th>Change</th>
              <th>Before</th>
              <th>After</th>
            </tr>
          </thead>
          <tbody>
            {items.map((item) => (
              <tr key={`${item.kind}|${item.sheet ?? ''}|${item.label}`}>
                <td>
                  <div className="tiny muted">{itemKindName(item.kind)}</div>
                  {item.sheet ? `${item.sheet}: ` : ''}
                  {item.label}
                  <CutMark clipped={item.clipped} />
                </td>
                <td>{item.change}</td>
                <td className="mono">{item.before ?? '(none)'}</td>
                <td className="mono">{item.after ?? '(none)'}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </TableScroll>
      <CutNote cut={cut} path="whatChanged.items" shown={items.length} />
    </>
  );
}

/**
 * "Row inserted on “Model” at row 14: Total opex", in the words the pages use (one table, in
 * shared/kinds), "added at the end" included.
 */
function structuralText(change: EvidenceStructuralChange): string {
  const key = structuralKindKey(change);
  const what = key ? kindName(key) : 'structure changed';
  const said = what.charAt(0).toUpperCase() + what.slice(1);
  if (key === 'sheetsRenamed') return `${said}: “${change.from ?? ''}” is now “${change.sheet}”`;
  if (key === 'sheetsAdded' || key === 'sheetsRemoved') return `${said}: “${change.sheet}”`;
  const column = change.kind.startsWith('col');
  const at = change.index
    ? column
      ? ` at column ${colLetters(change.index)}`
      : ` at row ${change.index}`
    : '';
  const label = change.label ? `: ${change.label}` : '';
  return `${said} on “${change.sheet}”${at}${label}`;
}

function structuralKey(change: EvidenceStructuralChange): string {
  return `${change.kind}|${change.sheet}|${change.index ?? change.from ?? ''}`;
}

type SheetMatching = NonNullable<EvidencePack['whatChanged']['rowMatching']>[number];
type KeyColumn = NonNullable<EvidencePack['whatChanged']['rowsMatchedByKey']>[number];

/** How one sheet's rows were matched, as the comparison reported it: one sentence. */
/** A column chosen to match a sheet's rows that the comparison could not use: why, or nothing. */
function notUsedSentence({ keyNotUsed }: SheetMatching): string {
  if (!keyNotUsed) return '';
  const column = `column ${colLetters(keyNotUsed.column)}${keyNotUsed.header ? ` (${keyNotUsed.header})` : ''}`;
  return ` ${column.charAt(0).toUpperCase()}${column.slice(1)} was chosen to match them, but ${WHY_NOT_USED[keyNotUsed.why]}, so it was not used.`;
}

function matchedSentence({ sheet, by, uncertainRows }: SheetMatching, keys: KeyColumn[]): string {
  if (by === 'key') {
    // the column as the comparison recorded it; never the file's setting
    const key = keys.find((k) => k.sheet === sheet);
    const column = key
      ? `column ${colLetters(key.column)}${key.header ? ` (${key.header})` : ''}`
      : null;
    // chosen by a person, or found by the comparison itself; a merge recorded before it was kept says neither
    const how =
      key?.named === true
        ? ', as chosen for the sheet'
        : key?.named === false
          ? ', which the comparison found: no value is in it twice'
          : '';
    return column
      ? `The rows of ${sheet} were matched by ${column}${how}.`
      : `The rows of ${sheet} were matched by the values in one column.`;
  }
  if (by === 'position')
    return `Some rows of ${sheet} were matched by their place on the sheet, not by what they hold: comparing them all would have taken too long.`;
  return `The rows of ${sheet} were matched by what they hold${uncertainRows ? `; ${plural(uncertainRows, 'row')} could be read either way` : ''}.`;
}

export function WhatChanged({
  changed,
  cut,
}: {
  changed: EvidencePack['whatChanged'];
  /** the lists the record cut, by where they are in the pack, with how many each has */
  cut: EvidencePack['cut'];
}): ReactElement {
  const structural = changed.structural ?? [];
  const cells = changed.cells ?? [];
  const paragraphs = changed.paragraphs ?? [];
  // a count of changes with none of them listed here: said, never an empty table under it
  const counted = changed.changes;
  const listsNone = [structural, cells, paragraphs, changed.items].every((list) => !list.length);
  const noneListed = counted !== undefined && counted > 0 && listsNone ? counted : null;
  return (
    <>
      {changed.notices.length ? (
        <div className="ev-notices" data-testid="evidence-notices">
          <b>What the comparison did not cover.</b> What was reviewed is no more than this record
          shows:
          <ul className="ev-list">
            {changed.notices.map((notice) => (
              <li key={notice}>{notice}</li>
            ))}
          </ul>
          <CutNote cut={cut} path="whatChanged.notices" shown={changed.notices.length} />
        </div>
      ) : null}
      <p className="ev-p">
        <b>{changed.summary}</b>
        {changed.recalculatedCells
          ? ` (${changed.recalculatedCells} cells only recalculated and are not listed).`
          : ''}
      </p>
      {noneListed !== null ? (
        <p className="ev-p" data-testid="evidence-none-listed">
          The comparison counts {plural(noneListed, 'change')}, and this record lists none of them
          one by one.
        </p>
      ) : null}
      {structural.length > 0 ? (
        <ul className="ev-list" data-testid="evidence-structural">
          {structural.map((change) => (
            <li key={structuralKey(change)}>{structuralText(change)}</li>
          ))}
        </ul>
      ) : null}
      <CutNote cut={cut} path="whatChanged.structural" shown={structural.length} />
      {cells.length > 0 ? (
        <TableScroll label="Cells changed">
          <table className="ev-table ev-cells" data-testid="evidence-cells">
            <thead>
              <tr>
                <th>Cell</th>
                <th>What</th>
                <th>Before</th>
                <th>After</th>
              </tr>
            </thead>
            <tbody>
              {cells.map((cell) => (
                // a cell is listed once, at its address in the draft
                <tr key={`${cell.sheet}!${cell.cell}`}>
                  <td>
                    <div className="mono">
                      {cell.sheet}!{cell.cell}
                    </div>
                    {cell.label ? <div className="tiny muted">{cell.label}</div> : null}
                    <CutMark clipped={cell.clipped} />
                  </td>
                  <td>{cell.type}</td>
                  <td>
                    {cell.before.value || '(empty)'}
                    {cell.before.formula ? (
                      <div className="mono tiny">{cell.before.formula}</div>
                    ) : null}
                  </td>
                  <td>
                    {cell.after.value || '(empty)'}
                    {cell.after.formula ? (
                      <div className="mono tiny">{cell.after.formula}</div>
                    ) : null}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </TableScroll>
      ) : null}
      <CutNote cut={cut} path="whatChanged.cells" shown={cells.length} />
      {paragraphs.length > 0 ? (
        <TableScroll label="Paragraphs changed">
          <table className="ev-table">
            <thead>
              <tr>
                <th>Change</th>
                <th>Before</th>
                <th>After</th>
              </tr>
            </thead>
            <tbody>
              {paragraphs.map((paragraph, index) => (
                // oxlint-disable-next-line react/no-array-index-key -- paragraph changes carry no id; the list is fixed and never reordered
                <tr key={index}>
                  <td>
                    {paragraph.change}
                    {paragraph.section ? (
                      <div className="tiny muted">{paragraph.section}</div>
                    ) : null}
                    <CutMark clipped={paragraph.clipped} />
                  </td>
                  <td className="serif">{paragraph.before ?? '—'}</td>
                  <td className="serif">{paragraph.after ?? '—'}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </TableScroll>
      ) : null}
      <CutNote cut={cut} path="whatChanged.paragraphs" shown={paragraphs.length} />
      <ItemTable items={changed.items} cut={cut} />
      {changed.alsoDifferent?.length ? (
        <p className="ev-p" data-testid="evidence-also-different">
          <b>Also different.</b> What the comparison found different but lists no item for:{' '}
          {changed.alsoDifferent.join('; ')}.
        </p>
      ) : null}
      {changed.notRecalculated.length ? (
        <p className="ev-p" data-testid="evidence-not-recalculated">
          <b>Not recalculated.</b> The app could not compute these formulas, so their values are the
          ones Excel last stored and may be out of date:{' '}
          <span className="mono">{changed.notRecalculated.join(', ')}</span>.
        </p>
      ) : null}
      {changed.rowMatching?.length ? (
        <p className="ev-p" data-testid="evidence-row-matching">
          <b>How rows were matched.</b>{' '}
          {changed.rowMatching
            .map(
              (sheet) =>
                matchedSentence(sheet, changed.rowsMatchedByKey ?? []) + notUsedSentence(sheet),
            )
            .join(' ')}
        </p>
      ) : null}
    </>
  );
}

export function OutputImpact({ impact }: { impact: KeyOutputImpact }): ReactElement {
  return (
    <>
      <p className="ev-p small muted">
        {impact.comparison}
        {impact.note ? `. ${impact.note}` : ''}
      </p>
      <TableScroll label="Key outputs">
        <table className="ev-table">
          <thead>
            <tr>
              <th>Output</th>
              <th>Cell</th>
              <th className="num">Before</th>
              <th className="num">After</th>
              <th className="num">Change</th>
            </tr>
          </thead>
          <tbody>
            {impact.outputs.map((output) => (
              <tr key={output.output}>
                <td>{output.output}</td>
                <td className="mono">{output.cell}</td>
                <td className="num">{output.before}</td>
                <td className="num">{output.after}</td>
                <td className="num">
                  <b>{output.change}</b>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </TableScroll>
    </>
  );
}
