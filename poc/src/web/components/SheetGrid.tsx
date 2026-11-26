import { useEffect, useMemo, useRef } from 'react';
import type { CellModel, SheetModel } from '../../engine/xlsx/types';
import type { AxisEntry, CellChange } from '../../engine/xlsx/diff';

export type { AxisEntry, CellChange };

export function colLetters(c: number): string {
  let s = '';
  for (let n = c; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}
export const a1 = (r: number, c: number) => `${colLetters(c)}${r}`;
export const key = (r: number, c: number) => `${r}:${c}`;

export interface Selection { r: number; c: number; side: 'new' | 'old' }

function styleOf(cell?: CellModel): { cls: string; style: React.CSSProperties } {
  const out: React.CSSProperties = {};
  let cls = '';
  if (!cell) return { cls, style: out };
  if (typeof cell.value === 'number' || (cell.value && typeof cell.value === 'object' && 'date' in cell.value)) cls += ' num';
  for (const p of (cell.styleKey ?? '').split('|')) {
    if (p === 'b') cls += ' b';
    else if (p === 'i') cls += ' i';
    else if (p.startsWith('c') && p.length === 9 && p.slice(1) !== 'FF000000') out.color = `#${p.slice(3)}`;
    else if (p.startsWith('f') && p.length === 9) out.background = `#${p.slice(3)}`;
  }
  return { cls, style: out };
}

/** Scroll a container so that el is centred, without scrolling the page itself. */
export function scrollWithin(container: HTMLElement, el: HTMLElement) {
  const c = container.getBoundingClientRect(), e = el.getBoundingClientRect();
  container.scrollTo({
    top: container.scrollTop + (e.top - c.top) - c.height / 2 + e.height / 2,
    left: container.scrollLeft + (e.left - c.left) - c.width / 2 + e.width / 2,
    behavior: 'smooth',
  });
}

export function plainAxis(n: number, extra = 0): AxisEntry[] {
  const out: AxisEntry[] = [];
  for (let i = 1; i <= n + extra; i++) out.push({ old: i, new: i, status: 'same' });
  return out;
}

export interface GridProps {
  rows: AxisEntry[];
  cols: AxisEntry[];
  before?: SheetModel;
  after?: SheetModel;
  changes?: Map<string, CellChange>;
  selected?: Selection | null;
  onSelect?: (s: Selection) => void;
  marks?: Set<string>;
  edited?: Map<string, string>;
  hideRecalc?: boolean;
  scrollToken?: number;
  testId?: string;
}

const PX_PER_CHAR = 7.2;

export function Grid({ rows, cols, before, after, changes, selected, onSelect, marks, edited, hideRecalc, scrollToken, testId }: GridProps) {
  const ref = useRef<HTMLDivElement>(null);
  const widths = useMemo(() => cols.map((ce) => {
    const w = (ce.new && after?.colWidths?.[ce.new]) || (ce.old && before?.colWidths?.[ce.old]) || 10;
    return Math.max(48, Math.min(360, Math.round(w * PX_PER_CHAR + 8)));
  }), [cols, after, before]);

  useEffect(() => {
    if (!selected || !ref.current) return;
    const el = ref.current.querySelector<HTMLElement>(`td[data-k="${selected.side}:${selected.r}:${selected.c}"]`);
    if (el) scrollWithin(ref.current, el);
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [scrollToken]);

  return (
    <div className="grid-wrap" ref={ref} data-testid={testId}>
      <table className={`sheet ${hideRecalc ? 'hide-recalc' : ''}`} style={{ width: 44 + widths.reduce((a, b) => a + b, 0) }}>
        <colgroup>
          <col style={{ width: 44 }} />
          {widths.map((w, i) => <col key={i} style={{ width: w }} />)}
        </colgroup>
        <thead>
          <tr>
            <th className="corner rh" />
            {cols.map((ce, i) => {
              const k = ce.status === 'inserted' ? 'k-ins' : ce.status === 'deleted' ? 'k-del' : '';
              const isSel = selected && ((selected.side === 'new' && ce.new === selected.c) || (selected.side === 'old' && ce.old === selected.c && ce.new === null));
              return (
                <th key={i} className={`${k} ${isSel ? 'sel-col' : ''}`} title={ce.status !== 'same' ? (ce.status === 'inserted' ? 'Column inserted' : 'Column deleted') : undefined}>
                  {colLetters(ce.new ?? ce.old!)}
                </th>
              );
            })}
          </tr>
        </thead>
        <tbody>
          {rows.map((re, ri) => {
            const rowCls = re.status === 'inserted' ? 'r-ins' : re.status === 'deleted' ? 'r-del' : '';
            const rowSel = selected && ((selected.side === 'new' && re.new === selected.r) || (selected.side === 'old' && re.old === selected.r && re.new === null));
            return (
              <tr key={ri} className={`${rowCls} ${rowSel ? 'sel-row' : ''}`}>
                <th className="rh" title={re.status === 'inserted' ? 'Row inserted' : re.status === 'deleted' ? 'Row deleted' : undefined}>
                  {re.new ?? re.old}
                </th>
                {cols.map((ce, ci) => {
                  const useOld = re.new === null || ce.new === null;
                  const side: 'new' | 'old' = useOld ? 'old' : 'new';
                  const r = useOld ? re.old : re.new;
                  const c = useOld ? ce.old : ce.new;
                  if (r === null || c === null) return <td key={ci} />;
                  const sheet = useOld ? before : after;
                  const cell = sheet?.cells[key(r, c)];
                  const { cls, style } = styleOf(cell);
                  let k = '';
                  if (!useOld && re.status === 'same' && ce.status === 'inserted') k = 'k-ins';
                  if (useOld && re.status === 'same' && ce.status === 'deleted') k = 'k-del';
                  const ch = !useOld ? changes?.get(key(r, c)) : undefined;
                  const ed = !useOld ? edited?.get(key(r, c)) : undefined;
                  const chCls = ed !== undefined ? 'c-edited' : ch ? `c-${ch.type}` : '';
                  const isSel = selected && selected.side === side && selected.r === r && selected.c === c;
                  const hasMark = !useOld && marks?.has(key(r, c));
                  const text = ed !== undefined ? ed : cell?.text ?? '';
                  return (
                    <td
                      key={ci}
                      data-k={`${side}:${r}:${c}`}
                      className={`${cls} ${k} ${chCls} ${isSel ? 'sel' : ''}`}
                      style={chCls || k || rowCls ? { color: style.color } : style}
                      title={ch && ch.before ? `Before: ${ch.before.text}${ch.before.formula ? `  (=${ch.before.formula})` : ''}` : cell?.formula ? `=${cell.formula}` : undefined}
                      onClick={() => onSelect?.({ r, c, side })}
                    >
                      {text}
                      {hasMark && <span className="cmark" />}
                    </td>
                  );
                })}
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
}
