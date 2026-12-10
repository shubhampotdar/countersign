// @vitest-environment jsdom
/**
 * A cell the engine did not trace (its formulas reach too far) must not read as one that nothing
 * feeds: the cell details say the trace was cut short, in the engine's words.
 */
import { render, screen } from '@testing-library/react';
import { describe, expect, it, vi } from 'vitest';
import type * as Engine from '../../src/engine/browser';
import type { CellChange, SheetDiff, WorkbookModel } from '../../src/engine/browser';
import { TraceDetails } from '../../src/web/components/xlsx-diff/TraceDetails';
import { traceCell } from '../../src/web/components/xlsx-diff/trace';

const CUT_SHORT =
  'Some cells depend on too many others through formulas to trace them all at once.';

vi.mock('../../src/engine/browser', async (original) => ({
  ...(await original<typeof Engine>()),
  driversOfDetailed: () => ({ drivers: [], notice: CUT_SHORT }),
  outputsFedDetailed: () => ({ labels: ['Net margin'], notice: CUT_SHORT }),
}));

const empty: WorkbookModel = { sheets: [] };
const sheet = { oldName: 'Model', newName: 'Model' } as SheetDiff;

describe('a trace the engine cut short', () => {
  it('carries the reason for a recalculated cell', () => {
    const change = { type: 'recalc', oldR: 1, oldC: 1, newR: 1, newC: 1 } as CellChange;
    const trace = traceCell({
      selected: { side: 'new', r: 1, c: 1 },
      sheet,
      change,
      edits: [],
      before: empty,
      after: empty,
      outputs: null,
    });
    expect(trace).toEqual({ movedBy: [], notice: CUT_SHORT });
  });

  it('carries the reason beside the outputs it did reach for an edited cell', () => {
    const change = { type: 'input', oldR: 1, oldC: 1, newR: 1, newC: 1 } as CellChange;
    const trace = traceCell({
      selected: { side: 'new', r: 1, c: 1 },
      sheet,
      change,
      edits: [],
      before: empty,
      after: empty,
      outputs: [{ id: 1, label: 'Net margin', before: null, after: null }],
    });
    expect(trace).toEqual({ feeds: ['Net margin'], notice: CUT_SHORT });
  });

  it('is said in the cell details instead of "no edit feeds this cell"', () => {
    render(<TraceDetails trace={{ movedBy: [], notice: CUT_SHORT }} onDriver={() => undefined} />);
    expect(screen.getByTestId('trace-notice').textContent).toContain(CUT_SHORT);
    expect(screen.queryByTestId('cell-drivers-none')).toBeNull();
  });

  it('is said under the outputs that were found', () => {
    render(
      <TraceDetails
        trace={{ feeds: ['Net margin'], notice: CUT_SHORT }}
        onDriver={() => undefined}
      />,
    );
    expect(screen.getByTestId('cell-feeds').textContent).toContain('Net margin');
    expect(screen.getByTestId('trace-notice').textContent).toContain(CUT_SHORT);
  });
});
