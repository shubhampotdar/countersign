/**
 * A diff as text for a terminal or `git diff`: what changed, sheet by sheet
 * or paragraph by paragraph, then the other kinds of item, then what the
 * engine simplified. Each list stops after `limit` entries unless `all`.
 */
import type {
  BlockDiff,
  CellChange,
  ChangeRun,
  DocDiff,
  ItemChange,
  SheetDiff,
  StructuralChange,
  WorkbookDiff,
} from '../engine';

export interface RenderOptions {
  /** entries listed per sheet, or per list, before "and N more" */
  limit: number;
  /** list every entry */
  all: boolean;
}

export const DEFAULT_RENDER: RenderOptions = { limit: 50, all: false };

/** A value longer than this is cut in the middle. */
const VALUE_LENGTH = 80;
/** An unchanged stretch of a paragraph longer than this keeps only its ends. */
const CONTEXT_LENGTH = 60;
const CONTEXT_END = 25;

const TYPE_LABEL: Record<ChangeRun['type'], string> = {
  input: 'input',
  formula: 'formula',
  recalc: 'recalculated',
  format: 'format',
};

export function short(text: string, length = VALUE_LENGTH): string {
  const flat = text.replace(/\s*\n\s*/g, ' ⏎ ');
  if (flat.length <= length) return flat;
  const half = Math.floor((length - 1) / 2);
  return `${flat.slice(0, half)}…${flat.slice(flat.length - half)}`;
}

function plural(count: number, one: string, many = `${one}s`): string {
  return `${count.toLocaleString('en-US')} ${count === 1 ? one : many}`;
}

/** The entries to list, and a line for the rest. */
function capped<T>(items: T[], options: RenderOptions): { shown: T[]; more: string | null } {
  if (options.all || items.length <= options.limit) return { shown: items, more: null };
  const rest = items.length - options.limit;
  return {
    shown: items.slice(0, options.limit),
    more: `… and ${rest.toLocaleString('en-US')} more (--all lists every one)`,
  };
}

// ---------------------------------------------------------------- workbooks

function cellText(change: CellChange, side: 'before' | 'after'): string {
  const snapshot = change[side];
  if (!snapshot) return '(empty)';
  if (change.type === 'format') return snapshot.numFmt ? `format ${snapshot.numFmt}` : 'General';
  if (snapshot.formula !== undefined && change.type !== 'recalc') return `=${snapshot.formula}`;
  return snapshot.text === '' ? '(empty)' : snapshot.text;
}

function cellLine(change: CellChange): string {
  const label = change.label ? `  ${short(change.label, 40)}` : '';
  const hardcoded = change.hardcoded ? ' (formula replaced by a typed value)' : '';
  const format = change.formatToo && change.type !== 'format' ? ', format too' : '';
  return `${change.newAddr}${label}  ${TYPE_LABEL[change.type]}${format}: ${short(cellText(change, 'before'))} → ${short(cellText(change, 'after'))}${hardcoded}`;
}

/** One run of cells changed the same way: a cell, or a range with its first cell as the example. */
function runLine(sheet: SheetDiff, run: ChangeRun): string {
  const first = sheet.changes[run.first];
  if (run.count === 1 && first) return cellLine(first);
  const label = run.label ? `  ${short(run.label, 40)}` : '';
  const example = first
    ? `, e.g. ${first.newAddr}: ${short(cellText(first, 'before'), 30)} → ${short(cellText(first, 'after'), 30)}`
    : '';
  return `${run.range}${label}  ${TYPE_LABEL[run.type]}, ${plural(run.count, 'cell')}${example}`;
}

/** "Rows inserted: 5–6, 12" from the structural changes of one kind. */
function axisLines(changes: StructuralChange[]): string[] {
  // past the end of the data a line holding something was added at the end, not inserted (diff.ts atEnd)
  const kinds: Array<[StructuralChange['kind'], boolean, string, (n: number) => string]> = [
    ['row-inserted', false, 'Rows inserted', String],
    ['row-inserted', true, 'Rows added at the end', String],
    ['row-deleted', false, 'Rows deleted (numbered as they were)', String],
    ['col-inserted', false, 'Columns inserted', columnName],
    ['col-inserted', true, 'Columns added at the end', columnName],
    ['col-deleted', false, 'Columns deleted (lettered as they were)', columnName],
  ];
  const lines: string[] = [];
  for (const [kind, atEnd, title, name] of kinds) {
    const indexes = changes
      .filter((change) => change.kind === kind && Boolean(change.atEnd) === atEnd)
      .map((change) => change.index)
      .toSorted((a, b) => a - b);
    if (!indexes.length) continue;
    const spans: string[] = [];
    let start = indexes[0];
    let end = start;
    for (const index of [...indexes.slice(1), Number.NaN]) {
      if (index === end + 1) {
        end = index;
        continue;
      }
      spans.push(start === end ? name(start) : `${name(start)}–${name(end)}`);
      start = index;
      end = index;
    }
    lines.push(`${title}: ${spans.join(', ')}`);
  }
  return lines;
}

function columnName(index: number): string {
  let letters = '';
  for (let n = index; n > 0; n = Math.floor((n - 1) / 26))
    letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  return letters;
}

function sheetTitle(sheet: SheetDiff): string {
  const name = sheet.newName ?? sheet.oldName ?? '';
  switch (sheet.status) {
    case 'added':
      return `Sheet “${name}”: added`;
    case 'removed':
      return `Sheet “${sheet.oldName ?? name}”: removed`;
    case 'renamed':
      return `Sheet “${sheet.oldName}”: renamed to “${sheet.newName}”`;
    case 'modified':
    case 'unchanged':
      return `Sheet “${name}”: changed`;
    default:
      return unknownStatus('sheet', sheet.status);
  }
}

function sheetCounts(sheet: SheetDiff): string {
  const counts = sheet.counts;
  const parts = [
    counts.input && plural(counts.input, 'input'),
    counts.formula && plural(counts.formula, 'formula', 'formulas'),
    counts.recalc && `${counts.recalc.toLocaleString('en-US')} recalculated`,
    counts.format && plural(counts.format, 'format change'),
  ].filter(Boolean);
  return parts.length ? ` (${parts.join(', ')})` : '';
}

export function renderWorkbookDiff(
  diff: WorkbookDiff,
  options: RenderOptions = DEFAULT_RENDER,
): string[] {
  const lines = [`Workbook: ${diff.summary}`];
  for (const sheet of diff.sheets) {
    if (sheet.status === 'unchanged') continue;
    lines.push('', sheetTitle(sheet) + sheetCounts(sheet));
    if (sheet.status === 'removed') continue;
    for (const line of axisLines(sheet.structural)) lines.push(`  ${line}`);
    const { shown, more } = capped(sheet.runs, options);
    for (const run of shown) lines.push(`  ${runLine(sheet, run)}`);
    if (more) lines.push(`  ${more}`);
  }
  lines.push(
    ...itemLines('Defined names', diff.definedNames, options),
    ...itemLines('Notes', diff.cellNotes, options),
    ...itemLines('Data validation', diff.dataValidations, options),
    ...itemLines('Conditional formats', diff.conditionalFormats, options),
    ...itemLines('Sheet order', diff.sheetOrder, options),
    ...itemLines('Sheet visibility', diff.sheetVisibility, options),
    ...itemLines('Tables', diff.tables, options),
  );
  if (diff.alsoDifferent?.length)
    lines.push('', 'Also different:', ...diff.alsoDifferent.map((what) => `  ${what}`));
  if (diff.notRecalculated?.length) {
    const { shown, more } = capped(diff.notRecalculated, options);
    lines.push(
      '',
      'Not recalculated (the later version’s value is as saved):',
      `  ${shown.join(', ')}`,
    );
    if (more) lines.push(`  ${more}`);
  }
  lines.push(...noticeLines(diff.notices));
  return lines;
}

// ---------------------------------------------------------------- documents

/** A paragraph's word changes in the way `git diff --word-diff` writes them. */
function wordDiff(block: BlockDiff): string {
  return block.segments
    .map((segment, i) => {
      if (segment.op === 'ins') return `{+${segment.text}+}`;
      if (segment.op === 'del') return `[-${segment.text}-]`;
      return context(segment.text, i === 0, i === block.segments.length - 1);
    })
    .join('');
}

/** An unchanged stretch, cut to its ends when long: only the end before a change, the start after one. */
function context(text: string, first: boolean, last: boolean): string {
  if (text.length <= CONTEXT_LENGTH) return text;
  if (first) return `…${text.slice(-CONTEXT_END)}`;
  if (last) return `${text.slice(0, CONTEXT_END)}…`;
  return `${text.slice(0, CONTEXT_END)} … ${text.slice(-CONTEXT_END)}`;
}

function paragraph(index: number | null): string {
  return index === null ? 'paragraph ?' : `paragraph ${(index + 1).toLocaleString('en-US')}`;
}

function blockLines(blocks: BlockDiff[], block: BlockDiff): string[] {
  const section = block.section ? ` (${short(block.section, 40)})` : '';
  const text = block.segments.map((segment) => segment.text).join('');
  if (block.move?.from !== undefined) {
    const from = blocks[block.move.from];
    const title = `${capital(paragraph(block.newIndex))}${section}: moved from ${paragraph(from?.oldIndex ?? null)}`;
    return block.move.edited
      ? [`${title}, and reworded`, `  ${wordDiff(block)}`]
      : [title, `  ${short(text)}`];
  }
  switch (block.status) {
    case 'inserted':
      return [
        `${capital(paragraph(block.newIndex))}${section}: inserted`,
        `  {+${short(text, 200)}+}`,
      ];
    case 'deleted':
      return [
        `${capital(paragraph(block.oldIndex))} as it was${section}: deleted`,
        `  [-${short(text, 200)}-]`,
      ];
    case 'same':
    case 'modified': {
      const words = block.segments.some((segment) => segment.op !== 'eq');
      if (!words) return [`${capital(paragraph(block.newIndex))}${section}: formatting changed`];
      const style = block.styleChanged ? ', formatting too' : '';
      return [
        `${capital(paragraph(block.newIndex))}${section}: changed${style}`,
        `  ${wordDiff(block)}`,
      ];
    }
    default:
      return unknownStatus('paragraph', block.status);
  }
}

/** A status the engine added that this rendering does not know yet: refused rather than shown as another. */
function unknownStatus(what: string, status: never): never {
  throw new Error(
    `The ${what} status ${JSON.stringify(status)} is not one the command line knows.`,
  );
}

function capital(text: string): string {
  return text.charAt(0).toUpperCase() + text.slice(1);
}

export function renderDocDiff(diff: DocDiff, options: RenderOptions = DEFAULT_RENDER): string[] {
  const lines = [`Document: ${diff.summary}`];
  // a move is shown once, at its new place
  const changed = diff.blocks.filter(
    (block) => block.status !== 'same' && block.move?.to === undefined,
  );
  const { shown, more } = capped(changed, options);
  for (const block of shown) lines.push('', ...blockLines(diff.blocks, block));
  if (more) lines.push('', more);
  lines.push(
    ...itemLines('Headers and footers', diff.headersFooters, options),
    ...itemLines('Footnotes and endnotes', diff.notes, options),
  );
  if (diff.alsoDifferent?.length)
    lines.push('', 'Also different:', ...diff.alsoDifferent.map((what) => `  ${what}`));
  lines.push(...noticeLines(diff.notices));
  return lines;
}

// ---------------------------------------------------------------- both

function itemLines(
  title: string,
  items: ItemChange[] | undefined,
  options: RenderOptions,
): string[] {
  if (!items?.length) return [];
  const { shown, more } = capped(items, options);
  const lines = ['', title];
  for (const item of shown) {
    const label = short(item.label, 60);
    if (item.change === 'added') lines.push(`  added    ${label}: ${short(item.after ?? '')}`);
    else if (item.change === 'removed')
      lines.push(`  removed  ${label}: ${short(item.before ?? '')}`);
    else
      lines.push(`  changed  ${label}: ${short(item.before ?? '')} → ${short(item.after ?? '')}`);
  }
  if (more) lines.push(`  ${more}`);
  return lines;
}

function noticeLines(notices: string[] | undefined): string[] {
  if (!notices?.length) return [];
  return ['', 'Notices', ...notices.map((notice) => `  ${notice}`)];
}
