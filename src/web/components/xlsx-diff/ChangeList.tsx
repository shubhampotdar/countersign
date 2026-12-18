/**
 * The workbook change list: per sheet, its sheet-level, row and column and
 * cell changes, with recalculated cells folded under a toggle unless the
 * filter asks for them.
 */
import type { ReactElement } from 'react';
import { ArrowRight, ChevronDown, ChevronRight } from 'lucide-react';
import type { CellChange, ChangeRun, SheetDiff, StructuralChange } from '../../../engine/browser';
import { T } from '../../../shared/glossary';
import { XLSX_KINDS, type KindDef, type KindKey } from '../../../shared/kinds';
import { capitalize, NOT_KNOWN, plural } from '../../format';
import { colLetters } from '../sheet-grid/addresses';
import { isInsertion, isRowChange, itemKey, passesFilter, type ChangeItem } from './items';
import { columnName, type MovedRow } from './row-matching';

const KIND_BY_KEY = new Map<KindKey, KindDef>(XLSX_KINDS.map((def) => [def.key, def]));

function toneOf(kind: KindKey): string {
  return KIND_BY_KEY.get(kind)?.tone ?? 'format';
}

export function ChangeGroup({
  sheet,
  items,
  active,
  current,
  recalcOpen,
  onToggleRecalc,
  onOpen,
}: {
  sheet: SheetDiff;
  /** this sheet's entries */
  items: ChangeItem[];
  active: ReadonlySet<KindKey>;
  current: ChangeItem | null;
  recalcOpen: boolean;
  onToggleRecalc: () => void;
  onOpen: (item: ChangeItem) => void;
}): ReactElement | null {
  if (sheet.status === 'unchanged') return null;
  const shown = items.filter((item) => passesFilter(item, active));
  const main = shown.filter((item) => item.kind !== 'recalc');
  const recalc = shown.filter((item) => item.kind === 'recalc');
  if (!main.length && !recalc.length) return null;
  // with the recalculated filter on they are listed like any other change
  const recalcListed = active.has('recalc');
  const rows = (list: ChangeItem[]): ReactElement[] =>
    list.map((item) => (
      <ItemRow
        key={itemKey(item)}
        item={item}
        active={current === item}
        onClick={() => onOpen(item)}
      />
    ));
  return (
    <div className="chg-group">
      <div className="chg-group-h">
        <span>{sheet.newName ?? sheet.oldName}</span>
        <span>{sheet.status === 'modified' ? '' : sheet.status}</span>
      </div>
      {rows(main)}
      {recalc.length > 0 && !recalcListed ? (
        <>
          <button
            type="button"
            className="chg muted"
            onClick={onToggleRecalc}
            aria-expanded={recalcOpen}
            data-testid="recalc-toggle"
          >
            {recalcOpen ? <ChevronDown size={14} /> : <ChevronRight size={14} />}
            <span>
              <i className="swatch recalc" style={{ verticalAlign: -1 }} />{' '}
              {recalcCells(sheet.counts.recalc)} <span className="tiny">(downstream effect)</span>
            </span>
          </button>
          {recalcOpen ? rows(recalc) : null}
        </>
      ) : null}
      {recalcListed ? rows(recalc) : null}
    </div>
  );
}

/** "40 recalculated cells": the engine's count for the sheet, whose runs it never cuts short. */
function recalcCells(n: number | undefined): string {
  return n === undefined ? `Recalculated cells: ${NOT_KNOWN}` : plural(n, 'recalculated cell');
}

function ItemRow({
  item,
  active,
  onClick,
}: {
  item: ChangeItem;
  active: boolean;
  onClick: () => void;
}): ReactElement {
  const activeClass = active ? 'active' : '';
  let className = `chg ${activeClass}`;
  let body: ReactElement;
  if (item.type === 'sheet') {
    className = `chg sheet-item ${activeClass}`;
    body = (
      <>
        <i className={`swatch ${toneOf(item.kind)} sw`} />
        <div className="grow">
          <b>{item.text}</b>
        </div>
      </>
    );
  } else if (item.type === 'structural') {
    body = <StructuralRow change={item.change} move={item.move} />;
  } else {
    body = <RunRow kind={item.kind} run={item.run} cell={item.firstCell} />;
  }
  return (
    <button
      type="button"
      className={className}
      onClick={onClick}
      data-testid="change-item"
      data-kind={item.kind}
    >
      {body}
    </button>
  );
}

function structuralTitle(change: StructuralChange): string {
  const row = isRowChange(change);
  if (change.atEnd) return row ? T.rowAdded : T.colAdded;
  if (isInsertion(change)) return row ? T.rowInserted : T.colInserted;
  return row ? T.rowDeleted : T.colDeleted;
}

/** Where a moved row went, or came from, and which of its cells changed. */
function movedText(move: MovedRow, inserted: boolean): string {
  const where = inserted ? `Moved here from row ${move.from}` : `Moved to row ${move.to}`;
  if (!move.edited) return where;
  return move.differing.length
    ? `${where}, edited: ${move.differing.map(columnName).join(', ')}`
    : `${where}, edited`;
}

function StructuralRow({
  change,
  move,
}: {
  change: StructuralChange;
  move?: MovedRow;
}): ReactElement {
  const inserted = isInsertion(change);
  const where = isRowChange(change) ? `Row ${change.index}` : `Column ${colLetters(change.index)}`;
  return (
    <>
      <i className={`swatch ${inserted ? 'ins' : 'del'} sw`} />
      <div className="grow" style={{ minWidth: 0 }}>
        <div>
          <b>{structuralTitle(change)}</b>{' '}
          <span className="addr">
            {where}
            {inserted ? '' : ' (before)'}
          </span>
        </div>
        {change.label ? <div className="vals ellipsis">{change.label}</div> : null}
        {move ? (
          <div className="vals" data-testid="moved-row">
            {movedText(move, inserted)}
          </div>
        ) : null}
      </div>
    </>
  );
}

function formulaText(snapshot: CellChange['before']): string | undefined {
  return snapshot?.formula ? `=${snapshot.formula}` : undefined;
}

/** Before → after for the first cell of a run, in the form that suits its kind. */
function CellValues({ cell }: { cell: CellChange }): ReactElement {
  if (cell.type === 'formula') {
    const was = formulaText(cell.before) ?? (cell.before?.text || 'empty');
    return (
      <span title={`Before: ${was}`}>
        {cell.hardcoded ? (
          <>
            <span className="from mono-s">{formulaText(cell.before) ?? 'formula'}</span>{' '}
            <ArrowRight size={10} /> <span className="to">{cell.after?.text}</span>
          </>
        ) : (
          <span className="to mono-s">
            {formulaText(cell.after) ?? (cell.after?.text || 'empty')}
          </span>
        )}
      </span>
    );
  }
  if (cell.type === 'format') {
    const formatChanged = cell.before?.numFmt !== cell.after?.numFmt && cell.after?.numFmt;
    return (
      <span className="muted">
        formatting only
        {formatChanged ? ` · ${cell.before?.text} → ${cell.after?.text}` : ''}
      </span>
    );
  }
  return (
    <>
      <span className="from">{cell.before?.text || 'empty'}</span> <ArrowRight size={10} />{' '}
      <span className="to">{cell.after?.text || 'empty'}</span>
    </>
  );
}

function RunRow({
  kind,
  run,
  cell,
}: {
  kind: KindKey;
  run: ChangeRun;
  cell: CellChange;
}): ReactElement {
  const hardcoded = KIND_BY_KEY.get('hardcoded');
  return (
    <>
      <i className={`swatch ${toneOf(kind)} sw`} />
      <div className="grow" style={{ minWidth: 0 }}>
        <div className="row" style={{ gap: 6 }}>
          <span className="ellipsis">{run.label ?? cell.label ?? run.range}</span>
          <span className="addr">{run.range}</span>
        </div>
        {kind === 'hardcoded' && hardcoded ? (
          <div className="vals">
            <span className="hc-tag">
              {capitalize(run.count === 1 ? hardcoded.one : hardcoded.many)}
            </span>
          </div>
        ) : null}
        <div className="vals ellipsis">
          <CellValues cell={cell} />
        </div>
        {run.count > 1 ? (
          <div className="tiny muted run-note">
            {plural(run.count, 'cell')}
            {cell.type === 'formula' && !cell.hardcoded ? ' changed the same way' : ''}
          </div>
        ) : null}
      </div>
    </>
  );
}
