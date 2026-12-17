// @vitest-environment jsdom
/**
 * Word tables in the document diff are drawn as rows and cells, each word change in its cell (they
 * were monospace text with bars between cells), and a changed paragraph keeps its bold, italic and
 * underline (only unchanged ones did).
 */
import { render, screen, within } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import type { BlockDiff, DocBlock, DocDiff, DocModel } from '../../src/engine/browser';
import { PageBlock } from '../../src/web/components/doc-diff/PageBlock';
import { ParagraphInspector } from '../../src/web/components/doc-diff/ParagraphInspector';

const table = (index: number, rows: string[][]): DocBlock => ({
  index,
  kind: 'table',
  text: rows.map((row) => row.join(' | ')).join('\n'),
  rows,
});
const RENT_BEFORE = table(0, [
  ['Item', 'Rent'],
  ['Office', '100'],
]);
const RENT_AFTER = table(0, [
  ['Item', 'Rent'],
  ['Office', '120'],
]);
const CHANGED: BlockDiff = {
  status: 'modified',
  oldIndex: 0,
  newIndex: 0,
  segments: [
    { op: 'eq', text: 'Item | Rent\nOffice | ' },
    { op: 'del', text: '100' },
    { op: 'ins', text: '120' },
  ],
};

function draw(
  block: BlockDiff,
  before: DocBlock[],
  after: DocBlock[],
  mode: 'inline' | 'sbs' = 'inline',
): HTMLElement {
  const diff = { blocks: [block] } as unknown as DocDiff;
  const { container } = render(
    <PageBlock
      diff={diff}
      block={block}
      index={0}
      before={{ blocks: before } satisfies DocModel}
      after={{ blocks: after } satisfies DocModel}
      mode={mode}
      selected={false}
      threadCount={0}
      onSelect={() => undefined}
    />,
  );
  return container;
}

const cellsOf = (container: HTMLElement): string[][] =>
  [...container.querySelectorAll('table.doc-table tr')].map((tr) =>
    [...tr.querySelectorAll('td')].map((td) => td.textContent ?? ''),
  );

describe('a Word table in the document diff', () => {
  it('is drawn as rows and cells, each change in its cell, with no bars between cells', () => {
    const page = draw(CHANGED, [RENT_BEFORE], [RENT_AFTER]);
    expect(page.querySelectorAll('table.doc-table')).toHaveLength(1);
    expect(cellsOf(page)).toEqual([
      ['Item', 'Rent'],
      ['Office', '100120'],
    ]);
    const changed = page.querySelectorAll('td')[3];
    expect(changed.querySelector('del')?.textContent).toBe('100');
    expect(changed.querySelector('ins')?.textContent).toBe('120');
    expect(page.textContent).not.toContain('|');
  });

  it('side by side: each column draws its own table, the old value one side, the new the other', () => {
    const page = draw(CHANGED, [RENT_BEFORE], [RENT_AFTER], 'sbs');
    const [was, now] = [...page.querySelectorAll('table.doc-table')];
    expect(was.querySelectorAll('td')[3].textContent).toBe('100');
    expect(now.querySelectorAll('td')[3].textContent).toBe('120');
  });

  it('a row put in: the table before and the table after, each named, the new row put in', () => {
    const grown = table(0, [
      ['Item', 'Rent'],
      ['Office', '120'],
      ['Store', '30'],
    ]);
    const page = draw(
      { ...CHANGED, segments: [...CHANGED.segments, { op: 'ins', text: '\nStore | 30' }] },
      [RENT_BEFORE],
      [grown],
    );
    const tables = [...page.querySelectorAll('table.doc-table')];
    expect(tables.map((t) => t.querySelector('caption')?.textContent)).toEqual([
      'The table before (its rows or cells changed in number)',
      'The table after',
    ]);
    const added = tables[1].querySelectorAll('tr')[2];
    expect([...added.querySelectorAll('ins')].map((i) => i.textContent)).toEqual(['Store', '30']);
  });

  it('a table put in is drawn as a table, all of it put in', () => {
    const page = draw(
      { status: 'inserted', oldIndex: null, newIndex: 0, segments: [] },
      [],
      [RENT_AFTER],
    );
    expect(cellsOf(page)).toEqual([
      ['Item', 'Rent'],
      ['Office', '120'],
    ]);
    expect(page.querySelectorAll('td ins')).toHaveLength(4);
  });

  it('an unchanged table is a table too', () => {
    const page = draw(
      { status: 'same', oldIndex: 0, newIndex: 0, segments: [] },
      [RENT_AFTER],
      [RENT_AFTER],
    );
    expect(cellsOf(page)[1]).toEqual(['Office', '120']);
  });

  it('in the paragraph details, before and after are tables with the change in its cell', () => {
    const diff = { blocks: [CHANGED] } as unknown as DocDiff;
    render(
      <ParagraphInspector
        diff={diff}
        block={CHANGED}
        before={{ blocks: [RENT_BEFORE] }}
        after={{ blocks: [RENT_AFTER] }}
        threads={[]}
      />,
    );
    const shown = screen.getByTestId('doc-inspector');
    const [was, now] = within(shown).getAllByRole('table');
    expect(was.querySelectorAll('td')[3].textContent).toBe('100');
    expect(now.querySelectorAll('td')[3].textContent).toBe('120');
  });
});

// a heading across both columns, and a name down two rows: Word's gridSpan and vMerge
const MERGED_ROWS = [
  ['Rent schedule', ''],
  ['Office', '100'],
  ['', '120'],
];
const merged = (rows: string[][]): DocBlock => ({
  ...table(0, rows),
  spans: [
    [
      { col: 2, row: 1 },
      { col: 1, row: 0 },
    ],
    [
      { col: 1, row: 2 },
      { col: 1, row: 1 },
    ],
    [
      { col: 1, row: 0 },
      { col: 1, row: 1 },
    ],
  ],
});
const spanOf = (cell: Element): string =>
  `${cell.textContent} ${cell.getAttribute('colspan') ?? 1}×${cell.getAttribute('rowspan') ?? 1}`;

describe('a Word table with merged cells (fourteenth web look, should 7)', () => {
  it('draws a merged cell once, across the columns and rows it covers', () => {
    const page = draw(
      { status: 'same', oldIndex: 0, newIndex: 0, segments: [] },
      [merged(MERGED_ROWS)],
      [merged(MERGED_ROWS)],
    );
    expect(
      [...page.querySelectorAll('tr')].map((row) => [...row.querySelectorAll('td')].map(spanOf)),
    ).toEqual([['Rent schedule 2×1'], ['Office 1×2', '100 1×1'], ['120 1×1']]);
  });

  it('keeps the merged cells in a redline, the change in its cell', () => {
    const after = merged([
      ['Rent schedule', ''],
      ['Office', '130'],
      ['', '120'],
    ]);
    const page = draw(
      {
        status: 'modified',
        oldIndex: 0,
        newIndex: 0,
        segments: [
          { op: 'eq', text: 'Rent schedule | \nOffice | ' },
          { op: 'del', text: '100' },
          { op: 'ins', text: '130' },
          { op: 'eq', text: '\n | 120' },
        ],
      },
      [merged(MERGED_ROWS)],
      [after],
    );
    const cells = page.querySelectorAll('td');
    expect(cells).toHaveLength(4);
    expect(cells[0].getAttribute('colspan')).toBe('2');
    expect(cells[1].getAttribute('rowspan')).toBe('2');
    expect(cells[2].querySelector('ins')?.textContent).toBe('130');
  });

  it('a table without spans is drawn cell for cell, as before', () => {
    const page = draw(
      { status: 'same', oldIndex: 0, newIndex: 0, segments: [] },
      [RENT_AFTER],
      [RENT_AFTER],
    );
    expect(page.querySelectorAll('td[colspan], td[rowspan]')).toHaveLength(0);
  });
});

describe('a changed paragraph keeps its formatting', () => {
  it('a bold word changed: the old word struck through in bold, the new one put in as written', () => {
    const before: DocBlock = {
      index: 0,
      kind: 'p',
      text: 'The rent is 100.',
      runs: [{ text: 'The rent is ' }, { text: '100', b: true }, { text: '.' }],
    };
    const after: DocBlock = {
      index: 0,
      kind: 'p',
      text: 'The rent is 120.',
      runs: [{ text: 'The rent is ' }, { text: '120', b: true, u: true }, { text: '.' }],
    };
    const page = draw(
      {
        status: 'modified',
        oldIndex: 0,
        newIndex: 0,
        segments: [
          { op: 'eq', text: 'The rent is ' },
          { op: 'del', text: '100' },
          { op: 'ins', text: '120' },
          { op: 'eq', text: '.' },
        ],
      },
      [before],
      [after],
    );
    const gone = page.querySelector('del') as HTMLElement;
    const put = page.querySelector('ins') as HTMLElement;
    expect([gone.textContent, gone.style.fontWeight]).toEqual(['100', '700']);
    expect([put.textContent, put.style.fontWeight, put.style.textDecoration]).toEqual([
      '120',
      '700',
      'underline',
    ]);
    expect(page.textContent).toBe('The rent is 100120.');
  });
});
